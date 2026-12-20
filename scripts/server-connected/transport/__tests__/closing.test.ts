/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Close races of the loopback wire (server task 5.1): the pristine workbook after a close, a
// listener that closes inside a status delivery, and a dropped channel that keeps no timer and
// names an overflow. In memory with a manual clock (`memory.ts`); no listener and no network.
import { describe, expect, test } from 'bun:test';
import { createHash } from 'node:crypto';
import {
  ManualScheduler,
  hello,
} from '../../../../packages/server/src/workbook-connection/__tests__/harness';
import { createLoopbackTransport, type TransportState } from '../browser-transport';
import { POLL_BASE_BYTES, type LoopbackLimits } from '../protocol';
import { flush, memoryHost } from './memory';

const SOURCE = 'synthetic workbook';
const DIGEST = createHash('sha256').update(SOURCE).digest('hex');
const json = (value: unknown, status = 200) => Response.json(value, { status });
const hang = (signal: AbortSignal | null | undefined) =>
  new Promise<Response>((_resolve, reject) =>
    signal?.addEventListener('abort', () => reject(new Error('aborted')), { once: true })
  );

type WorkbookRoute = (init: RequestInit) => Promise<Response> | Response;

function transport(workbook: WorkbookRoute = () => new Response(SOURCE)) {
  const timers = new ManualScheduler();
  let channels = 0;
  const t = createLoopbackTransport({
    base: 'http://127.0.0.1:5349',
    timers,
    fetch: (async (input: RequestInfo | URL, init: RequestInit = {}) => {
      const url = new URL(String(input));
      switch (url.pathname) {
        case '/attach':
          return json({ ok: true, secret: '0'.repeat(64), sha256: DIGEST, bytes: SOURCE.length });
        case '/workbook':
          return workbook(init);
        case '/channel':
          return json({ ok: true, channel: ++channels });
        case '/receive':
          return hang(init.signal);
        case '/send':
        case '/detach':
          return json({ ok: true });
        default:
          throw new Error('route');
      }
    }) as typeof fetch,
  });
  const client = { channelUp() {}, channelDown() {}, receive() {} };
  return { t, timers, client };
}

const outcome = (p: Promise<Uint8Array>) =>
  p.then(
    (bytes) => `bytes:${bytes.byteLength}`,
    (error: Error) => error.message
  );

describe('the pristine workbook and close', () => {
  test('the control: the checked bytes', async () => {
    const { t } = transport();
    await t.attach();
    expect(await outcome(t.workbook())).toBe(`bytes:${SOURCE.length}`);
    await t.close();
  });

  test('a close before the answer arrives wins', async () => {
    const answer = Promise.withResolvers<Response>();
    const { t } = transport(() => answer.promise);
    await t.attach();
    const result = outcome(t.workbook());
    await t.close();
    answer.resolve(new Response(SOURCE));
    expect(await result).toBe('closed');
  });

  test('a close while the body is read or its digest is checked wins', async () => {
    for (const ticks of [0, 1, 2, 4, 8]) {
      const { t } = transport();
      await t.attach();
      const result = outcome(t.workbook());
      for (let i = 0; i < ticks; i += 1) await null;
      await t.close();
      expect(await result).toBe('closed');
    }
  });

  test('a close before the answer: its body is cancelled, never read', async () => {
    const answer = Promise.withResolvers<Response>();
    const { t } = transport(() => answer.promise);
    await t.attach();
    const result = outcome(t.workbook());
    await t.close();
    const seen = { pulls: 0, cancels: 0 };
    const body = new ReadableStream<Uint8Array>(
      {
        pull(controller) {
          seen.pulls += 1;
          controller.enqueue(new TextEncoder().encode(SOURCE));
          controller.close();
        },
        cancel() {
          seen.cancels += 1;
        },
      },
      { highWaterMark: 0 }
    );
    answer.resolve(new Response(body));
    expect(await result).toBe('closed');
    expect(seen).toEqual({ pulls: 0, cancels: 1 });
  });

  test('a close that aborts the request says closed', async () => {
    const { t } = transport((init) => hang(init.signal));
    await t.attach();
    const result = outcome(t.workbook());
    await t.close();
    expect(await result).toBe('closed');
  });

  test('a close before a refused answer still says closed', async () => {
    const answer = Promise.withResolvers<Response>();
    const { t } = transport(() => answer.promise);
    await t.attach();
    const result = outcome(t.workbook());
    await t.close();
    answer.resolve(json({ ok: false, code: 'unattached' }, 401));
    expect(await result).toBe('closed');
  });
});

describe('status deliveries', () => {
  test('a listener that closes on open: no listener hears open after closed', async () => {
    const { t, client } = transport();
    await t.attach();
    const first: TransportState[] = [];
    const second: TransportState[] = [];
    t.subscribe((s) => {
      first.push(s.state);
      if (s.state === 'open') void t.close();
    });
    t.subscribe((s) => second.push(s.state));
    await t.open(client).catch(() => {});
    await flush();
    expect(t.state()).toBe('closed');
    expect(first).toEqual(['reopening', 'open', 'closed']);
    expect(second).toEqual(['reopening', 'closed']);
  });

  test('a listener that retries on down: no listener hears down after reopening', async () => {
    let refused = 0;
    const timers = new ManualScheduler();
    const t = createLoopbackTransport({
      base: 'http://127.0.0.1:5349',
      timers,
      fetch: (async (input: RequestInfo | URL, init: RequestInit = {}) => {
        const path = new URL(String(input)).pathname;
        if (path === '/attach')
          return json({ ok: true, secret: '0'.repeat(64), sha256: DIGEST, bytes: 1 });
        if (path === '/channel' && refused++ === 0) return json({ ok: false }, 503);
        if (path === '/channel') return json({ ok: true, channel: 1 });
        if (path === '/receive') return hang(init.signal);
        return json({ ok: true });
      }) as typeof fetch,
    });
    await t.attach();
    const first: TransportState[] = [];
    const second: TransportState[] = [];
    t.subscribe((s) => {
      first.push(s.state);
      if (s.state === 'down') t.retry();
    });
    t.subscribe((s) => second.push(s.state));
    await t.open({ channelUp() {}, channelDown() {}, receive() {} }).catch(() => {});
    await flush();
    expect(first).toEqual(['reopening', 'down', 'reopening', 'open']);
    expect(second).toEqual(['reopening', 'reopening', 'open']);
    await t.close();
  });

  test('a listener removed during a delivery does not hear it', async () => {
    const { t, client } = transport();
    await t.attach();
    const heard: TransportState[] = [];
    let stop = () => {};
    t.subscribe(() => stop());
    stop = t.subscribe((s) => heard.push(s.state));
    await t.open(client);
    expect(heard).toEqual([]);
    await t.close();
  });
});

describe('a dropped channel in the host', () => {
  const tiny: Partial<LoopbackLimits> = { maxReplyBytes: POLL_BASE_BYTES + 8 };
  for (const action of ['close', 'replace', 'detach', 'overflow'] as const) {
    test(`${action} answers the waiting poll and leaves no timer of the old channel`, async () => {
      const h = memoryHost(action === 'overflow' ? tiny : undefined);
      await h.attach();
      const ch = await h.channel();
      const poll = await h.request('GET', `/receive?channel=${ch}&after=0`);
      expect(poll.ended).toBe(false);
      if (action === 'close') await h.host.close();
      if (action === 'replace') await h.channel();
      if (action === 'detach') await h.request('POST', '/detach');
      // Every host message is over the reply bound: the welcome overflows.
      if (action === 'overflow') await h.request('POST', `/send?channel=${ch}&seq=1`, hello());
      expect(poll.ended).toBe(true);
      expect(poll.status).toBe(410);
      expect(poll.json().code).toBe(action === 'overflow' ? 'overflow' : 'channel-closed');
      // Only the idle timer of a new channel stays.
      expect(h.timers.pending).toBe(action === 'replace' ? 1 : 0);
      h.timers.advance(60_000);
      expect(h.host.counters().idleCloses).toBe(action === 'replace' ? 1 : 0);
      await h.host.close();
      expect(h.timers.pending).toBe(0);
    });
  }

  test('later requests on an overflowed channel name the overflow; others do not', async () => {
    const h = memoryHost(tiny);
    await h.attach();
    const ch = await h.channel();
    await h.request('POST', `/send?channel=${ch}&seq=1`, hello());
    expect(h.host.counters().overflows).toBe(1);
    const poll = await h.request('GET', `/receive?channel=${ch}&after=0`);
    const send = await h.request('POST', `/send?channel=${ch}&seq=2`, hello());
    expect([poll.status, poll.json().code]).toEqual([410, 'overflow']);
    expect([send.status, send.json().code]).toEqual([410, 'overflow']);
    const unknown = await h.request('GET', `/receive?channel=${ch + 5}&after=0`);
    expect([unknown.status, unknown.json().code]).toEqual([410, 'channel-closed']);
    // A new channel that is replaced names no overflow.
    const next = await h.channel();
    await h.channel();
    const replaced = await h.request('GET', `/receive?channel=${next}&after=0`);
    expect([replaced.status, replaced.json().code]).toEqual([410, 'channel-closed']);
    await h.host.close();
  });

  test('a newer poll answers the older one and keeps one waiter', async () => {
    const h = memoryHost();
    await h.attach();
    const ch = await h.channel();
    const older = await h.request('GET', `/receive?channel=${ch}&after=0`);
    const newer = await h.request('GET', `/receive?channel=${ch}&after=0`);
    expect([older.ended, older.json()]).toEqual([true, { ok: true, messages: [] }]);
    expect(newer.ended).toBe(false);
    // The poll timer of the newer poll only.
    expect(h.timers.pending).toBe(1);
    await h.host.close();
    expect(newer.status).toBe(410);
    expect(h.timers.pending).toBe(0);
  });
});
