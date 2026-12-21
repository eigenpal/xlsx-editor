/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The browser transport in memory (server task 5.1): `createLoopbackTransport` with a `fetch` of
// the test and a manual clock. No network. Cases: the reopen budget until a valid `opened`
// message, an explicit retry, forward gaps and repeats on the poll, ordered sends, close races
// with attach, channel setup, reopen timers and saves, bounded answers and save refusals.
import { describe, expect, test } from 'bun:test';
import { createHash } from 'node:crypto';
import { ManualScheduler } from '../../../../packages/server/src/workbook-connection/__tests__/harness';
import {
  createLoopbackTransport,
  type LoopbackTransportOptions,
  type TransportStatus,
} from '../browser-transport';

const SOURCE = 'synthetic saved bytes';
const DIGEST = createHash('sha256').update(SOURCE).digest('hex');
const SECRET = '0'.repeat(64);
const SAVE_HEADERS = {
  'content-length': String(SOURCE.length),
  'x-workbook-calculation': 'complete',
  'x-content-sha256': DIGEST,
};
const OPENED = { kind: 'opened', generation: 'g', revision: 1, lastRequestId: 0 };
const json = (value: unknown, status = 200) => Response.json(value, { status });
const attached = () => json({ ok: true, secret: SECRET, sha256: DIGEST, bytes: SOURCE.length });
const flush = async () => {
  for (let i = 0; i < 80; i += 1) await null;
};
/** A long poll that waits until its channel is aborted. */
const hang = (signal: AbortSignal | null | undefined) =>
  new Promise<Response>((_resolve, reject) =>
    signal?.addEventListener('abort', () => reject(new Error('aborted')), { once: true })
  );

type Route = (url: URL, init: RequestInit) => Promise<Response> | Response;

function make(routes: Record<string, Route> = {}, options: Partial<LoopbackTransportOptions> = {}) {
  const timers = new ManualScheduler();
  const trace: string[] = [];
  const calls: string[] = [];
  const statuses: TransportStatus[] = [];
  let channels = 0;
  let total = 0;
  const client = {
    channelDown: () => trace.push('down'),
    channelUp: () => trace.push('up'),
    receive: (m: unknown) =>
      trace.push(typeof m === 'string' ? `data:${m}` : `data:${(m as { kind: string }).kind}`),
  };
  const t = createLoopbackTransport({
    base: 'http://127.0.0.1:5349',
    timers,
    ...options,
    fetch: (async (input: RequestInfo | URL, init: RequestInit = {}) => {
      // A runaway loop fails the test instead of spinning.
      if (++total > 60) throw new Error('request limit');
      const url = new URL(String(input));
      calls.push(url.pathname + url.search);
      const route = routes[url.pathname];
      if (route) return route(url, init);
      switch (url.pathname) {
        case '/attach':
          return attached();
        case '/channel':
          return json({ ok: true, channel: ++channels });
        case '/receive':
          return hang(init.signal);
        case '/send':
          return json({ ok: true });
        case '/workbook':
          return new Response(SOURCE);
        case '/save':
          return new Response(SOURCE, { headers: SAVE_HEADERS });
        case '/detach':
          return json({ ok: true });
        default:
          throw new Error('route');
      }
    }) as typeof fetch,
  });
  t.subscribe((s) => statuses.push(s));
  const count = (path: string) => calls.filter((c) => c.startsWith(path)).length;
  return { t, timers, trace, calls, statuses, client, count };
}

/** A poll route that answers the first poll of each channel once, then waits. */
function firstPoll(answer: (channel: number) => Response | Promise<Response>): Route {
  const answered = new Set<string>();
  return (url, init) => {
    const ch = url.searchParams.get('channel')!;
    if (answered.has(ch)) return hang(init.signal);
    answered.add(ch);
    return answer(Number(ch));
  };
}

describe('the loopback browser transport', () => {
  test('attach, the checked workbook, one channel and a guarded save', async () => {
    const w = make();
    expect(await w.t.attach()).toEqual({ sha256: DIGEST, bytes: SOURCE.length });
    expect(new TextDecoder().decode(await w.t.workbook())).toBe(SOURCE);
    await w.t.open(w.client);
    expect(w.trace).toEqual(['down', 'up']);
    expect(w.t.status()).toEqual({ state: 'open', welcomed: false, reopensLeft: 3 });
    expect(await w.t.save(2)).toMatchObject({
      ok: true,
      bytes: SOURCE.length,
      calculation: 'complete',
      sha256: DIGEST,
    });
    await w.t.close();
    expect(w.t.state()).toBe('closed');
    expect(w.count('/detach')).toBe(1);
  });

  test('a workbook that is not the attached one is refused', async () => {
    for (const body of ['other bytes!!!!!!!!!!', SOURCE + 'x']) {
      const w = make({ '/workbook': () => new Response(body) });
      await w.t.attach();
      // Awaited before the close: a close wins over the digest check (`closing.test.ts`).
      await expect(w.t.workbook()).rejects.toThrow('workbook digest');
      await w.t.close();
    }
  });

  test('drops before a welcome use one budget, then down; the page hears it', async () => {
    let polls = 0;
    const w = make({
      '/receive': () => {
        polls += 1;
        throw new Error('outage');
      },
    });
    await w.t.attach();
    await w.t.open(w.client);
    await flush();
    for (let n = 0; n < 6; n += 1) {
      w.timers.advance(1000);
      await flush();
    }
    // The first channel and three new ones, each lost before an `opened` message.
    expect([polls, w.count('/channel')]).toEqual([4, 4]);
    expect(w.t.status()).toEqual({
      state: 'down',
      welcomed: false,
      reopensLeft: 0,
      reason: 'unavailable',
    });
    expect(w.timers.pending).toBe(0);
    expect(w.statuses.at(-1)?.state).toBe('down');
    expect(w.trace.filter((e) => e === 'down').length).toBe(5);
    // Sends while down go nowhere: the client keeps its input for the next hello.
    w.t.send({ kind: 'hello', generation: 'g', lastRequestId: 0 } as never);
    expect(w.count('/send')).toBe(0);
    await w.t.close();
  });

  test('a valid opened message restores the budget; another message does not', async () => {
    const answers: unknown[] = [{ kind: 'receipt' }, OPENED];
    const w = make({
      '/receive': firstPoll((ch) =>
        ch <= answers.length
          ? json({ ok: true, messages: [{ seq: 1, message: answers[ch - 1] }] })
          : Promise.reject(new Error('lost'))
      ),
    });
    await w.t.attach();
    await w.t.open(w.client);
    await flush();
    expect(w.t.status()).toMatchObject({ state: 'open', welcomed: false, reopensLeft: 3 });
    // The second poll of channel 1 waits; drop it through a failing send.
    const welcomed = make({
      '/receive': firstPoll(() => json({ ok: true, messages: [{ seq: 1, message: OPENED }] })),
      '/send': () => json({ ok: false }, 409),
    });
    await welcomed.t.attach();
    await welcomed.t.open(welcomed.client);
    await flush();
    expect(welcomed.t.status()).toMatchObject({ welcomed: true, reopensLeft: 3 });
    welcomed.t.send({ kind: 'hello' } as never);
    await flush();
    expect(welcomed.t.status()).toMatchObject({ state: 'reopening', reopensLeft: 2 });
    welcomed.timers.advance(250);
    await flush();
    expect(welcomed.t.status()).toMatchObject({ state: 'open', welcomed: true, reopensLeft: 3 });
    await welcomed.t.close();
    await w.t.close();
  });

  test('retry after down opens a channel now with a fresh budget', async () => {
    let online = false;
    const w = make({
      '/receive': (_u, init) => (online ? hang(init.signal) : Promise.reject(new Error('drop'))),
      '/channel': () =>
        online ? json({ ok: true, channel: 9 }) : Promise.reject(new Error('down')),
    });
    await w.t.attach();
    online = true;
    await w.t.open(w.client);
    online = false;
    // Drop the first channel through its poll: a new poll route answers at once.
    expect(w.t.retry()).toBe(false);
    await w.t.close();

    const x = make({
      '/receive': () => Promise.reject(new Error('drop')),
      '/channel': () =>
        online ? json({ ok: true, channel: 1 }) : Promise.reject(new Error('down')),
    });
    online = true;
    await x.t.attach();
    await x.t.open(x.client);
    online = false;
    await flush();
    for (const ms of [250, 500, 1000]) {
      x.timers.advance(ms);
      await flush();
    }
    expect(x.t.state()).toBe('down');
    expect(x.timers.pending).toBe(0);
    online = true;
    const ups = x.trace.filter((e) => e === 'up').length;
    expect(x.t.retry()).toBe(true);
    expect(x.t.status()).toMatchObject({ state: 'reopening', reopensLeft: 3 });
    await flush();
    expect(x.trace.filter((e) => e === 'up').length).toBe(ups + 1);
    // The new channel fails again before a welcome: the fresh budget runs down once more.
    online = false;
    for (const ms of [250, 500, 1000, 1000]) {
      x.timers.advance(ms);
      await flush();
    }
    expect(x.t.state()).toBe('down');
    expect(x.t.retry()).toBe(true);
    await x.t.close();
    expect(x.t.retry()).toBe(false);
    expect(x.timers.pending).toBe(0);
  });

  test('a forward gap never reaches the client and drops the channel at once', async () => {
    let polls = 0;
    const w = make({
      '/receive': firstPoll(() => {
        polls += 1;
        return json({
          ok: true,
          messages: [
            { seq: 1, message: 'first' },
            { seq: 3, message: 'late' },
          ],
        });
      }),
    });
    await w.t.attach();
    await w.t.open(w.client);
    await flush();
    expect(w.trace.slice(0, 4)).toEqual(['down', 'up', 'data:first', 'down']);
    expect(w.trace).not.toContain('data:late');
    expect([polls, w.t.state()]).toEqual([1, 'reopening']);
    await w.t.close();
  });

  test('repeats are skipped; an answer of repeats only, or a bad sequence, drops', async () => {
    const w = make({
      '/receive': (url, init) =>
        url.searchParams.get('after') === '0'
          ? json({
              ok: true,
              messages: [
                { seq: 1, message: 'first' },
                { seq: 1, message: 'repeat' },
                { seq: 2, message: 'last' },
              ],
            })
          : hang(init.signal),
    });
    await w.t.attach();
    await w.t.open(w.client);
    await flush();
    expect(w.trace).toEqual(['down', 'up', 'data:first', 'data:last']);
    expect(w.calls.filter((c) => c.startsWith('/receive'))).toEqual([
      '/receive?channel=1&after=0',
      '/receive?channel=1&after=2',
    ]);
    await w.t.close();

    for (const messages of [
      [{ seq: 0, message: 'zero' }],
      [{ seq: 1.5, message: 'half' }],
      [{ message: 'none' }],
    ]) {
      const b = make({ '/receive': firstPoll(() => json({ ok: true, messages })) });
      await b.t.attach();
      await b.t.open(b.client);
      await flush();
      expect([b.t.state(), b.trace.filter((e) => e.startsWith('data')).length]).toEqual([
        'reopening',
        0,
      ]);
      await b.t.close();
    }

    let replays = 0;
    const r = make({
      '/receive': (url) => {
        replays += 1;
        const after = Number(url.searchParams.get('after'));
        return json({ ok: true, messages: [{ seq: Math.max(1, after), message: 'one' }] });
      },
    });
    await r.t.attach();
    await r.t.open(r.client);
    await flush();
    // The second answer repeats the first only: no hot loop of polls.
    expect([replays, r.t.state()]).toEqual([2, 'reopening']);
    await r.t.close();
  });

  test('an answer over the reply bound drops the channel', async () => {
    const w = make(
      {
        '/receive': firstPoll(() =>
          json({ ok: true, messages: [{ seq: 1, message: 'x'.repeat(200) }] })
        ),
      },
      { maxReplyBytes: 128 }
    );
    await w.t.attach();
    await w.t.open(w.client);
    await flush();
    expect([w.t.state(), w.trace.includes('data:' + 'x'.repeat(200))]).toEqual([
      'reopening',
      false,
    ]);
    await w.t.close();
  });

  test('sends go one at a time in order; a lost answer goes again with the same number', async () => {
    const sends: string[] = [];
    let lose = true;
    const w = make({
      '/send': async (url, init) => {
        sends.push(`${url.searchParams.get('seq')}:${String(init.body)}`);
        if (lose) {
          lose = false;
          throw new Error('lost answer');
        }
        return json({ ok: true });
      },
    });
    await w.t.attach();
    await w.t.open(w.client);
    w.t.send({ kind: 'a' } as never);
    w.t.send({ kind: 'b' } as never);
    await flush();
    expect(sends).toEqual(['1:{"kind":"a"}', '1:{"kind":"a"}', '2:{"kind":"b"}']);
    expect(w.t.state()).toBe('open');
    await w.t.close();
  });

  test('close wins over a channel request that is still waiting', async () => {
    const setup = Promise.withResolvers<Response>();
    const w = make({ '/channel': () => setup.promise });
    await w.t.attach();
    const open = w.t.open(w.client).catch((e: Error) => e.message);
    await flush();
    await w.t.close();
    setup.resolve(json({ ok: true, channel: 1 }));
    expect(await open).toBe('closed');
    expect(w.t.state()).toBe('closed');
    expect(w.trace).not.toContain('up');
    expect(w.statuses.map((s) => s.state)).not.toContain('down');
  });

  test('close wins over a waiting attach and gives the late session back', async () => {
    const reply = Promise.withResolvers<Response>();
    const detaches: string[] = [];
    const w = make({
      '/attach': () => reply.promise,
      '/detach': (_u, init) => {
        detaches.push(String((init.headers as Record<string, string>)['x-connection-secret']));
        return json({ ok: true });
      },
    });
    const started = w.t.attach().catch((e: Error) => e.message);
    await flush();
    await w.t.close();
    reply.resolve(attached());
    expect(await started).toBe('closed');
    expect(w.t.state()).toBe('closed');
    expect(detaches).toEqual([SECRET]);
    expect(w.t.open(w.client)).rejects.toThrow('not attached');
  });

  test('close aborts an attach that has no answer yet', async () => {
    const w = make({ '/attach': (_u, init) => hang(init.signal) });
    const started = w.t.attach().catch((e: Error) => e.message);
    await flush();
    await w.t.close();
    expect(await started).toBe('closed');
    expect([w.t.state(), w.count('/detach')]).toEqual(['closed', 0]);
  });

  test('close clears a waiting reopen timer', async () => {
    const w = make({ '/receive': () => Promise.reject(new Error('down')) });
    await w.t.attach();
    await w.t.open(w.client);
    await flush();
    expect([w.t.state(), w.timers.pending]).toEqual(['reopening', 1]);
    await w.t.close();
    expect(w.timers.pending).toBe(0);
    w.timers.advance(10_000);
    await flush();
    expect(w.count('/channel')).toBe(1);
  });

  test('close stops a pending save before the detach answers; the detach is bounded', async () => {
    let saveSignal: AbortSignal | null = null;
    const w = make(
      {
        '/save': (_u, init) => {
          saveSignal = init.signal ?? null;
          return hang(init.signal);
        },
        '/detach': (_u, init) => hang(init.signal),
      },
      { detachMs: 500 }
    );
    await w.t.attach();
    await w.t.open(w.client);
    const save = w.t.save(2);
    await flush();
    let closed = false;
    const close = w.t.close().then(() => (closed = true));
    await flush();
    expect(saveSignal!.aborted).toBe(true);
    expect(await save).toEqual({ ok: false, code: 'closed', offers: [] });
    expect(closed).toBe(false);
    w.timers.advance(500);
    await close;
    expect(w.timers.pending).toBe(0);
    expect(w.trace.at(-1)).toBe('down');
    expect(await w.t.save(2)).toMatchObject({ ok: false, code: 'closed' });
  });

  test('one save at a time; a caller signal cancels; sizes and digests are checked', async () => {
    const gate = Promise.withResolvers<void>();
    const w = make({
      '/save': async (_u, init) => {
        await Promise.race([gate.promise, hang(init.signal)]);
        return new Response(SOURCE, { headers: SAVE_HEADERS });
      },
    });
    await w.t.attach();
    const stop = new AbortController();
    const first = w.t.save(2, 'plain', { signal: stop.signal });
    expect(await w.t.save(2)).toMatchObject({ ok: false, code: 'busy' });
    stop.abort();
    expect(await first).toMatchObject({ ok: false, code: 'cancelled' });
    gate.resolve();
    expect(await w.t.save(2)).toMatchObject({ ok: true });
    await w.t.close();

    const cases: [Record<string, string>, string, string][] = [
      [{ ...SAVE_HEADERS, 'content-length': '99999999' }, SOURCE, 'save-size'],
      [{ ...SAVE_HEADERS, 'x-content-sha256': 'a'.repeat(64) }, SOURCE, 'save-digest'],
      [{ ...SAVE_HEADERS, 'x-workbook-calculation': 'other' }, SOURCE, 'save-status'],
    ];
    for (const [headers, body, code] of cases) {
      const s = make({ '/save': () => new Response(body, { headers }) }, { maxSaveBytes: 1024 });
      await s.t.attach();
      expect(await s.t.save(2)).toMatchObject({ ok: false, code });
      await s.t.close();
    }
    const refused = make({
      '/save': () =>
        json({ ok: false, code: 'calculation-required', offers: ['stale-save', 7] }, 409),
    });
    await refused.t.attach();
    expect(await refused.t.save(2)).toEqual({
      ok: false,
      code: 'calculation-required',
      offers: ['stale-save'],
    });
    await refused.t.close();
  });
});
