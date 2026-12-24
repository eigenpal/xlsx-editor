/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The loopback host in memory (server task 5.1): `createConnectedHost` with request and response
// objects of the test, the bridge test facade (`harness.ts`) and a manual clock. No listener, no
// socket and no worker. Cases: exposure checks, sequencing, reply byte accounting, outbox and idle
// closes, and save delivery with the held last byte, an abortable drain, and a detach or a close
// that ends a pending save.
import { describe, expect, test } from 'bun:test';
import { createHash } from 'node:crypto';
import { EventEmitter } from 'node:events';
import type { IncomingMessage, ServerResponse } from 'node:http';
import {
  FakeAccess,
  HANDLE,
  ManualScheduler,
  TOKEN,
  hello,
} from '../../../../packages/server/src/workbook-connection/__tests__/harness';
import { createConnectedHost, type ConnectedHostSession, type ConnectedHost } from '../host-server';
import { POLL_BASE_BYTES, type LoopbackLimits } from '../protocol';

const SOURCE = new TextEncoder().encode('synthetic workbook bytes');
const DIGEST = createHash('sha256').update(SOURCE).digest('hex');
const ORIGIN = 'http://127.0.0.1:5348';
const AUTHORITY = '127.0.0.1:55555';

const flush = async () => {
  for (let i = 0; i < 64; i += 1) await null;
};

class FakeRequest extends EventEmitter {
  method: string;
  url: string;
  headers: Record<string, string | number>;
  constructor(method: string, url: string, headers: Record<string, string | number>) {
    super();
    this.method = method;
    this.url = url;
    this.headers = headers;
  }
  resume() {
    return this;
  }
}

class FakeResponse extends EventEmitter {
  destroyed = false;
  headersSent = false;
  ended = false;
  status = 0;
  headers: Record<string, string | number> = {};
  data: Uint8Array[] = [];
  /** `write` reports a full buffer while this is set. */
  pressure = false;
  get bytes() {
    return this.data.reduce((n, d) => n + d.byteLength, 0);
  }
  writeHead(status: number, headers: Record<string, string | number>) {
    this.headersSent = true;
    this.status = status;
    this.headers = headers;
    return this;
  }
  write(chunk: Uint8Array) {
    this.data.push(Uint8Array.from(chunk));
    return !this.pressure;
  }
  end(chunk?: Uint8Array) {
    if (chunk) this.write(chunk);
    this.ended = true;
    this.emit('finish');
    this.emit('close');
    return this;
  }
  destroy() {
    if (this.destroyed) return this;
    this.destroyed = true;
    this.emit('close');
    return this;
  }
  text() {
    return Buffer.concat(this.data).toString('utf8');
  }
  json() {
    return JSON.parse(this.text()) as Record<string, unknown>;
  }
}

type Save = ConnectedHostSession['edits']['save'];

function start(
  options: {
    limits?: Partial<LoopbackLimits>;
    save?: Save;
    calculate?: ConnectedHostSession['edits']['calculate'];
    grant?: () => string | null;
  } = {}
) {
  const timers = new ManualScheduler();
  const access = new FakeAccess();
  let detaches = 0;
  const edits = {
    read: access.read.bind(access),
    write: access.write.bind(access),
    calculate: options.calculate ?? (async () => ({ ok: false, failure: 'unsupported' })),
    save: options.save ?? (async () => ({ ok: false, failure: 'busy', stage: 'admission' })),
  } as unknown as ConnectedHostSession['edits'];
  const host: ConnectedHost = createConnectedHost({
    host: {
      edits,
      handle: HANDLE as unknown as ConnectedHostSession['handle'],
      revision: 1,
      summary: { sheets: 1 } as unknown as ConnectedHostSession['summary'],
      sheets: ['Items'],
      mode: 'manual',
      grant: options.grant ?? (() => TOKEN),
      sourceSha256: DIGEST,
    },
    pristine: SOURCE,
    allowedOrigin: ORIGIN,
    authority: AUTHORITY,
    limits: options.limits,
    timers,
    onDetach: () => (detaches += 1),
  });
  let secret = '';
  async function request(
    method: string,
    url: string,
    body: unknown = {},
    o: { pressure?: boolean; headers?: Record<string, string | number>; raw?: string } = {}
  ) {
    const bytes = Buffer.from(o.raw ?? JSON.stringify(body));
    const req = new FakeRequest(method, url, {
      host: AUTHORITY,
      origin: ORIGIN,
      'x-connection-secret': secret,
      'content-type': 'application/json',
      'content-length': bytes.byteLength,
      ...o.headers,
    });
    const res = new FakeResponse();
    res.pressure = o.pressure ?? false;
    host.handle(req as unknown as IncomingMessage, res as unknown as ServerResponse);
    req.emit('data', bytes);
    req.emit('end');
    await flush();
    return res;
  }
  async function attach() {
    const res = await request('POST', '/attach');
    secret = String(res.json().secret);
    return res;
  }
  async function channel() {
    return Number((await request('POST', '/channel')).json().channel);
  }
  return {
    host,
    timers,
    access,
    request,
    attach,
    channel,
    detaches: () => detaches,
    setSecret: (s: string) => (secret = s),
  };
}

/** A saved copy of `SOURCE` in two chunks; the iterator ends when `finish` settles. */
function saved(finish: Promise<void> = Promise.resolve(), bytes = SOURCE, digest = DIGEST) {
  const seen = { released: 0, signal: null as AbortSignal | null, finished: false };
  const save = (async (_handle: unknown, _grant: unknown, o: { signal: AbortSignal }) => {
    seen.signal = o.signal;
    return {
      ok: true,
      value: {
        status: { revision: 2, bytes: SOURCE.byteLength, incomplete: false, sha256: digest },
        chunks: (async function* () {
          yield bytes.subarray(0, 4);
          yield bytes.subarray(4);
          await finish;
          seen.finished = true;
        })(),
        async release() {
          seen.released += 1;
        },
        refusal: () => null,
      },
    };
  }) as unknown as Save;
  return { seen, save };
}

describe('the loopback host in memory', () => {
  test('the exact host and origin; one attach; the secret on every later route', async () => {
    const h = start();
    expect(
      (await h.request('POST', '/attach', {}, { headers: { origin: 'http://x' } })).status
    ).toBe(403);
    expect(
      (await h.request('POST', '/attach', {}, { headers: { host: 'localhost:55555' } })).status
    ).toBe(421);
    // The refusals did not use the single attach.
    expect((await h.attach()).status).toBe(200);
    expect((await h.request('POST', '/attach')).status).toBe(409);
    const workbook = await h.request('GET', '/workbook');
    expect(workbook.status).toBe(200);
    expect(workbook.headers['x-content-sha256']).toBe(DIGEST);
    expect(new Uint8Array(Buffer.concat(workbook.data))).toEqual(SOURCE);
    h.setSecret('f'.repeat(64));
    expect((await h.request('POST', '/channel')).status).toBe(401);
    await h.host.close();
    expect((await h.request('POST', '/channel')).status).toBe(503);
  });

  test('ordered delivery: a welcome, a duplicate send taken once, refused gaps', async () => {
    const h = start();
    await h.attach();
    const ch = await h.channel();
    expect((await h.request('POST', `/send?channel=${ch}&seq=2`, hello())).status).toBe(409);
    expect((await h.request('POST', `/send?channel=${ch}&seq=1`, hello())).status).toBe(200);
    // The same number again: a retry after a lost answer, taken once.
    const again = await h.request('POST', `/send?channel=${ch}&seq=1`, hello());
    expect(again.json()).toMatchObject({ ok: true, duplicate: true });
    const r = await h.request('GET', `/receive?channel=${ch}&after=0`);
    expect(r.status).toBe(200);
    const messages = r.json().messages as { seq: number; message: { kind: string } }[];
    expect(messages.map((m) => [m.seq, m.message.kind])).toEqual([[1, 'opened']]);
    expect(JSON.stringify(messages)).not.toContain(TOKEN);
    expect(h.host.counters()).toMatchObject({ sends: 1, duplicateSends: 1 });
    // A poll cannot acknowledge a message that the host never sent.
    expect((await h.request('GET', `/receive?channel=${ch}&after=5`)).status).toBe(409);
    expect((await h.request('GET', `/receive?channel=${ch + 1}&after=0`)).status).toBe(410);
    await h.host.close();
  });

  test('bounded bodies and content types', async () => {
    const h = start({ limits: { maxBodyBytes: 64 } });
    await h.attach();
    const ch = await h.channel();
    const big = { ...hello(), pad: 'x'.repeat(100) };
    expect((await h.request('POST', `/send?channel=${ch}&seq=1`, big)).status).toBe(413);
    const typed = await h.request('POST', `/send?channel=${ch}&seq=1`, hello(), {
      headers: { 'content-type': 'text/plain' },
    });
    expect(typed.status).toBe(415);
    const invalid = await h.request('POST', `/send?channel=${ch}&seq=1`, null, { raw: '{' });
    expect(invalid.status).toBe(400);
    expect(invalid.headers['content-type']).toBe('application/json');
    expect(invalid.headers['x-content-type-options']).toBe('nosniff');
    expect(invalid.json()).toEqual({ ok: false, code: 'malformed' });
    await h.host.close();
  });

  test('reply byte accounting: an exact fit is sent, one byte less closes the channel', async () => {
    const probe = start();
    await probe.attach();
    const pch = await probe.channel();
    await probe.request('POST', `/send?channel=${pch}&seq=1`, hello());
    const full = await probe.request('GET', `/receive?channel=${pch}&after=0`);
    const size = full.bytes;
    await probe.host.close();
    expect(size).toBeGreaterThan(POLL_BASE_BYTES);
    for (const [limit, fits] of [
      [size, true],
      [size - 1, false],
      [64, false],
    ] as const) {
      const h = start({ limits: { maxReplyBytes: limit } });
      await h.attach();
      const ch = await h.channel();
      await h.request('POST', `/send?channel=${ch}&seq=1`, hello());
      const r = await h.request('GET', `/receive?channel=${ch}&after=0`);
      if (fits) {
        expect([r.status, r.bytes]).toEqual([200, limit]);
      } else {
        // The welcome can never fit: the channel closes, and no answer passes the bound.
        expect(r.status).toBe(410);
        expect(h.host.counters().overflows).toBe(1);
      }
      expect(r.status !== 200 || r.bytes <= limit).toBe(true);
      await h.host.close();
    }
  });

  test('reply byte accounting counts the separator: two messages one byte short go apart', async () => {
    const probe = start();
    await probe.attach();
    const pch = await probe.channel();
    await probe.request('POST', `/send?channel=${pch}&seq=1`, hello());
    const item =
      (await probe.request('GET', `/receive?channel=${pch}&after=0`)).bytes - POLL_BASE_BYTES;
    await probe.host.close();
    // Two items and their comma need POLL_BASE_BYTES + 2 * item + 1 bytes.
    const limit = POLL_BASE_BYTES + 2 * item;
    const h = start({ limits: { maxReplyBytes: limit } });
    await h.attach();
    const ch = await h.channel();
    await h.request('POST', `/send?channel=${ch}&seq=1`, hello());
    await h.request('POST', `/send?channel=${ch}&seq=2`, hello());
    const first = await h.request('GET', `/receive?channel=${ch}&after=0`);
    expect((first.json().messages as { seq: number }[]).map((m) => m.seq)).toEqual([1]);
    expect(first.bytes).toBeLessThanOrEqual(limit);
    const second = await h.request('GET', `/receive?channel=${ch}&after=1`);
    expect((second.json().messages as { seq: number }[]).map((m) => m.seq)).toEqual([2]);
    await h.host.close();
  });

  test('a full outbox and an absent reader close the channel', async () => {
    const h = start({ limits: { maxOutboxMessages: 1, idleMs: 1000 } });
    await h.attach();
    let ch = await h.channel();
    await h.request('POST', `/send?channel=${ch}&seq=1`, hello());
    await h.request('POST', `/send?channel=${ch}&seq=2`, hello());
    expect(h.host.counters()).toMatchObject({ overflows: 1, channelsClosed: 1 });
    expect((await h.request('GET', `/receive?channel=${ch}&after=0`)).status).toBe(410);
    ch = await h.channel();
    h.timers.advance(1000);
    expect(h.host.counters()).toMatchObject({ idleCloses: 1, channelsClosed: 2 });
    expect((await h.request('GET', `/receive?channel=${ch}&after=0`)).status).toBe(410);
    await h.host.close();
  });

  test('a waiting poll ends with an empty answer after the poll time', async () => {
    const h = start({ limits: { pollMs: 500 } });
    await h.attach();
    const ch = await h.channel();
    const r = await h.request('GET', `/receive?channel=${ch}&after=0`);
    expect(r.headersSent).toBe(false);
    h.timers.advance(500);
    expect(r.json()).toEqual({ ok: true, messages: [] });
    await h.host.close();
  });

  test('an ordinary save streams every byte with its digest and releases the copy once', async () => {
    const d = saved();
    const h = start({ save: d.save });
    await h.attach();
    const r = await h.request('POST', '/save', { revision: 2, kind: 'plain' });
    expect(r.status).toBe(200);
    expect(r.headers).toMatchObject({
      'content-length': SOURCE.byteLength,
      'x-content-sha256': DIGEST,
      'x-workbook-calculation': 'complete',
    });
    expect(new Uint8Array(Buffer.concat(r.data))).toEqual(SOURCE);
    expect([r.ended, r.destroyed, d.seen.released]).toEqual([true, false, 1]);
    expect(h.host.counters()).toMatchObject({ saves: 1, savedBytes: SOURCE.byteLength });
    await h.host.close();
  });

  test('the last byte waits for the end of the copy; a late failure leaves a short body', async () => {
    const late = Promise.withResolvers<void>();
    const d = saved(late.promise);
    const h = start({ save: d.save });
    await h.attach();
    const r = await h.request('POST', '/save', { revision: 2, kind: 'plain' });
    expect(r.bytes).toBe(SOURCE.byteLength - 1);
    late.reject(new Error('delivery expired'));
    await flush();
    expect([r.destroyed, r.ended, r.bytes, d.seen.released]).toEqual([
      true,
      false,
      SOURCE.byteLength - 1,
      1,
    ]);
    expect(h.host.counters().saveFaults).toBe(1);
    await h.host.close();
  });

  test('a digest mismatch never completes the body', async () => {
    const other = new Uint8Array(SOURCE.byteLength).fill(65);
    const d = saved(Promise.resolve(), other);
    const h = start({ save: d.save });
    await h.attach();
    const r = await h.request('POST', '/save', { revision: 2, kind: 'plain' });
    expect([r.destroyed, r.ended, d.seen.released]).toEqual([true, false, 1]);
    await h.host.close();
  });

  test('a disconnect during a blocked write aborts the drain and releases the copy', async () => {
    const d = saved();
    const h = start({ save: d.save });
    await h.attach();
    const r = await h.request('POST', '/save', { revision: 2, kind: 'plain' }, { pressure: true });
    expect(r.status).toBe(200);
    expect(r.listenerCount('drain')).toBe(1);
    r.destroy();
    await flush();
    expect(d.seen.signal?.aborted).toBe(true);
    expect([r.listenerCount('drain'), d.seen.released, d.seen.finished]).toEqual([0, 1, false]);
    await h.host.close();
  });

  test('one save at a time; a detach ends a pending save', async () => {
    const d = saved();
    const h = start({ save: d.save });
    await h.attach();
    const r = await h.request('POST', '/save', { revision: 2, kind: 'plain' }, { pressure: true });
    expect((await h.request('POST', '/save', { revision: 2, kind: 'plain' })).status).toBe(409);
    const detached = await h.request('POST', '/detach');
    expect(detached.status).toBe(200);
    expect(h.detaches()).toBe(1);
    expect([d.seen.signal?.aborted, r.destroyed, r.ended, d.seen.released]).toEqual([
      true,
      true,
      false,
      1,
    ]);
    expect((await h.request('POST', '/channel')).status).toBe(410);
    await h.host.close();
  });

  test('a close ends a pending save and waits for its release', async () => {
    const d = saved();
    const h = start({ save: d.save });
    await h.attach();
    const r = await h.request('POST', '/save', { revision: 2, kind: 'plain' }, { pressure: true });
    await h.host.close();
    expect([d.seen.signal?.aborted, r.destroyed, d.seen.released]).toEqual([true, true, 1]);
  });

  test('a save that needs a calculation tells the client that its result is gone', async () => {
    const h = start({
      calculate: (async () => ({
        ok: true,
        value: {
          revision: 1,
          generation: HANDLE.generation,
          resultSequence: 1,
          writerToken: 7,
          diagnostic: null,
        },
      })) as unknown as ConnectedHostSession['edits']['calculate'],
      save: (async () => ({
        ok: false,
        failure: 'calculation-required',
        stage: 'execution',
      })) as unknown as Save,
    });
    await h.attach();
    const ch = await h.channel();
    const { generation } = HANDLE;
    const send = (seq: number, message: object) =>
      h.request('POST', `/send?channel=${ch}&seq=${seq}`, message);
    await send(1, hello());
    await send(2, { kind: 'calculate', generation, revision: 1, scope: { kind: 'workbook' } });
    const before = await h.request('GET', `/receive?channel=${ch}&after=0`);
    const old = before.json().messages as { seq: number; message: Record<string, unknown> }[];
    expect(old.at(-1)?.message).toMatchObject({ kind: 'calculation', state: 'current' });
    expect((await h.request('POST', '/save', { revision: 1, kind: 'plain' })).status).toBe(409);
    const after = await h.request('GET', `/receive?channel=${ch}&after=${old.at(-1)!.seq}`);
    const next = after.json().messages as { message: Record<string, unknown> }[];
    expect(next.map((m) => m.message)).toMatchObject([{ kind: 'invalidated', revision: 1 }]);
    await h.host.close();
  });

  test('a save refusal passes its code and offers; no grant gives 403', async () => {
    const refusing = (async () => ({
      ok: false,
      failure: 'calculation-required',
      stage: 'admission',
      offers: ['stale-save', 'calculate-and-save'],
    })) as unknown as Save;
    const h = start({ save: refusing });
    await h.attach();
    const r = await h.request('POST', '/save', { revision: 2, kind: 'plain' });
    expect([r.status, r.json()]).toEqual([
      409,
      { ok: false, code: 'calculation-required', offers: ['stale-save', 'calculate-and-save'] },
    ]);
    expect((await h.request('POST', '/save', { revision: 0, kind: 'plain' })).status).toBe(400);
    expect((await h.request('POST', '/save', { revision: 2, kind: 'other' })).status).toBe(400);
    await h.host.close();
    const g = start({ grant: () => null });
    await g.attach();
    expect((await g.request('POST', '/save', { revision: 2, kind: 'plain' })).status).toBe(403);
    await g.host.close();
  });
});
