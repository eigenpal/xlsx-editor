/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Capacity drops of the loopback wire (server task 5.1): a bound that every new channel meets
// again, while each hello succeeds. The loopback host and the browser transport run in memory
// with the core connection controller (`memory.ts`), and the browser transport alone with a
// `fetch` of the test. No listener, no network and no worker.
import { describe, expect, test } from 'bun:test';
import { ConnectionController } from '../../../../packages/core/src/editor/connection/controller';
import type { ConnectionCommand } from '../../../../packages/core/src/editor/connection/types';
import {
  AREA,
  ManualScheduler,
  edit,
} from '../../../../packages/server/src/workbook-connection/__tests__/harness';
import {
  createLoopbackTransport,
  type LoopbackTransportOptions,
  type TransportClient,
  type TransportStatus,
} from '../browser-transport';
import type { LoopbackLimits } from '../protocol';
import { AUTHORITY, flush, memoryHost } from './memory';

const drain = async () => {
  for (let i = 0; i < 8; i += 1) await flush();
};

/** The host, the transport and the controller of one page, in memory. */
async function page(
  limits: Partial<LoopbackLimits>,
  browser: Partial<LoopbackTransportOptions> = {}
) {
  const m = memoryHost(limits);
  const t = createLoopbackTransport({
    base: `http://${AUTHORITY}`,
    fetch: m.fetch,
    timers: m.timers,
    ...browser,
  });
  const client = new ConnectionController({ transport: t, scheduler: m.timers });
  const heard: TransportStatus[] = [];
  t.subscribe((s) => heard.push(s));
  await t.attach();
  client.setView('Items', AREA);
  client.connect();
  await t.open(client);
  await drain();
  return {
    m,
    t,
    client,
    heard,
    channels: () => m.host.counters().channels,
    /** Enough time for every reopen delay of one budget (250, 500 and 1000 ms). */
    async wait() {
      for (let round = 0; round < 6; round += 1) {
        m.timers.advance(1000);
        await drain();
      }
    },
    async end() {
      client.dispose();
      await t.close();
      await m.host.close();
      await drain();
      expect(m.detaches()).toBe(1);
      expect(m.timers.pending).toBe(0);
    },
  };
}

const COMMAND = edit(1, 1).command as unknown as ConnectionCommand;

describe('a bound that every new channel meets again', () => {
  const cases: [string, Partial<LoopbackLimits>, Partial<LoopbackTransportOptions>, boolean][] = [
    ['a host reply bound under one view page', { maxReplyBytes: 320 }, {}, false],
    ['a host outbox bound under one view page', { maxOutboxBytes: 320 }, {}, false],
    ['a host body bound under one edit', { maxBodyBytes: 152 }, {}, true],
    ['a browser reply bound under one view page', {}, { maxReplyBytes: 320 }, false],
  ];
  for (const [name, limits, browser, body] of cases) {
    test(`${name}: four channels, then down for capacity; the input stays`, async () => {
      const p = await page(limits, browser);
      try {
        if (body) expect(p.client.submit(COMMAND).ok).toBe(true);
        await drain();
        await p.wait();
        // The first channel and the three of the budget: each one welcomed, then dropped.
        expect(p.channels()).toBe(4);
        expect(p.t.status()).toMatchObject({ state: 'down', reason: 'capacity' });
        expect(p.heard.at(-1)).toMatchObject({ state: 'down', reason: 'capacity' });
        expect(p.client.status().pending).toBe(body ? 1 : 0);
        // Nothing more happens without the page.
        await p.wait();
        expect(p.channels()).toBe(4);
        // A retry is one more bounded run, with the same input.
        expect(p.t.retry()).toBe(true);
        expect(p.t.status()).toEqual({ state: 'reopening', welcomed: false, reopensLeft: 3 });
        await drain();
        await p.wait();
        expect(p.channels()).toBe(8);
        expect(p.t.status()).toMatchObject({ state: 'down', reason: 'capacity' });
        expect(p.client.status().pending).toBe(body ? 1 : 0);
      } finally {
        await p.end();
      }
    });
  }

  test('the control: default bounds keep one channel and settle the edit', async () => {
    const p = await page({});
    try {
      expect(p.client.submit(COMMAND).ok).toBe(true);
      await drain();
      await p.wait();
      expect(p.channels()).toBe(1);
      expect(p.t.status()).toEqual({ state: 'open', welcomed: true, reopensLeft: 3 });
      expect(p.client.status().pending).toBe(0);
      expect(p.m.host.counters()).toMatchObject({ overflows: 0, refused: 0 });
    } finally {
      await p.end();
    }
  });
});

// ---- The browser transport alone --------------------------------------------------------------

const SECRET = '0'.repeat(64);
const DIGEST = 'd'.repeat(64);
const OPENED = { kind: 'opened', generation: 'g', revision: 1, lastRequestId: 0 };
const json = (value: unknown, status = 200) => Response.json(value, { status });
const hang = (signal: AbortSignal | null | undefined) =>
  new Promise<Response>((_resolve, reject) =>
    signal?.addEventListener('abort', () => reject(new Error('aborted')), { once: true })
  );

/**
 * A transport whose host welcomes each channel on poll `welcomeAt` and answers its other polls
 * with `later(channel, poll)`. The client sends one message on each `opened` message.
 */
function wire(
  later: (channel: number, poll: number) => Response | null,
  send: () => Response = () => json({ ok: true }),
  welcomeAt = 1
) {
  const timers = new ManualScheduler();
  const polls = new Map<number, number>();
  let channels = 0;
  let total = 0;
  const trace: string[] = [];
  let t: ReturnType<typeof createLoopbackTransport> | null = null;
  const client: TransportClient = {
    channelUp: () => trace.push('up'),
    channelDown: () => trace.push('down'),
    receive: () => t!.send({ kind: 'hello', generation: 'g', lastRequestId: 0 } as never),
  };
  t = createLoopbackTransport({
    base: 'http://127.0.0.1:5349',
    timers,
    fetch: (async (input: RequestInfo | URL, init: RequestInit = {}) => {
      if (++total > 200) throw new Error('request limit');
      const url = new URL(String(input));
      switch (url.pathname) {
        case '/attach':
          return json({ ok: true, secret: SECRET, sha256: DIGEST, bytes: 1 });
        case '/channel':
          return json({ ok: true, channel: ++channels });
        case '/send':
          return send();
        case '/detach':
          return json({ ok: true });
        case '/receive': {
          const ch = Number(url.searchParams.get('channel'));
          const n = (polls.get(ch) ?? 0) + 1;
          polls.set(ch, n);
          if (n === welcomeAt) return json({ ok: true, messages: [{ seq: 1, message: OPENED }] });
          return later(ch, n) ?? hang(init.signal);
        }
        default:
          throw new Error('route');
      }
    }) as typeof fetch,
  });
  const transport = t;
  return {
    t: transport,
    trace,
    channels: () => channels,
    async start() {
      await transport.attach();
      await transport.open(client);
      await flush(200);
    },
    async wait(rounds = 6) {
      for (let round = 0; round < rounds; round += 1) {
        timers.advance(1000);
        await flush(200);
      }
    },
  };
}

const overflow = () => json({ ok: false, code: 'overflow' }, 410);
const closed = () => json({ ok: false, code: 'channel-closed' }, 410);

describe('the run of capacity drops in the browser transport', () => {
  test('an overflow after each welcome ends in down for capacity', async () => {
    const w = wire((_ch, n) => (n === 2 ? overflow() : null));
    await w.start();
    await w.wait();
    expect(w.channels()).toBe(4);
    expect(w.t.status()).toMatchObject({ state: 'down', reason: 'capacity', welcomed: false });
    expect(w.trace.at(-1)).toBe('down');
    await w.t.close();
  });

  test('the control: a lost channel after each welcome keeps the restored budget', async () => {
    const w = wire((_ch, n) => (n === 2 ? closed() : null));
    await w.start();
    await w.wait(8);
    expect(w.channels()).toBeGreaterThan(4);
    expect(w.t.state()).not.toBe('down');
    await w.t.close();
  });

  test('a poll with nothing to deliver ends the run', async () => {
    // Channel 3 answers its second poll with no message, then overflows like the others.
    const w = wire((ch, n) => {
      if (ch === 3 && n === 2) return json({ ok: true, messages: [] });
      return (ch === 3 ? n === 3 : n === 2) ? overflow() : null;
    });
    await w.start();
    await w.wait(10);
    // Two drops, a quiet poll, then the four of a new run.
    expect(w.channels()).toBe(6);
    expect(w.t.status()).toMatchObject({ state: 'down', reason: 'capacity' });
    await w.t.close();
  });

  test('a poll with nothing to deliver before the welcome does not end the run', async () => {
    const w = wire(
      (_ch, n) => (n === 1 ? json({ ok: true, messages: [] }) : n === 3 ? overflow() : null),
      undefined,
      2
    );
    await w.start();
    await w.wait(10);
    expect(w.channels()).toBe(4);
    expect(w.t.status()).toMatchObject({ state: 'down', reason: 'capacity' });
    await w.t.close();
  });

  test('a send refused with 413 is a capacity drop; another refusal is not', async () => {
    const big = wire(
      () => null,
      () => json({ ok: false, code: 'too-large' }, 413)
    );
    await big.start();
    await big.wait();
    expect(big.channels()).toBe(4);
    expect(big.t.status()).toMatchObject({ state: 'down', reason: 'capacity' });
    await big.t.close();

    const other = wire(
      () => null,
      () => json({ ok: false, code: 'sequence' }, 409)
    );
    await other.start();
    await other.wait(8);
    expect(other.channels()).toBeGreaterThan(4);
    expect(other.t.state()).not.toBe('down');
    await other.t.close();
  });

  test('a retry ends the run: four more channels before down', async () => {
    const w = wire((_ch, n) => (n === 2 ? overflow() : null));
    await w.start();
    await w.wait();
    expect(w.t.status()).toMatchObject({ state: 'down', reason: 'capacity' });
    expect(w.t.retry()).toBe(true);
    expect(w.t.status().reason).toBeUndefined();
    await flush(200);
    await w.wait();
    expect(w.channels()).toBe(8);
    expect(w.t.status()).toMatchObject({ state: 'down', reason: 'capacity' });
    await w.t.close();
  });
});
