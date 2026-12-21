/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The watch channel of the loopback host in memory (server task 5.1): off by default, the host's
// own audit decision with the session grant, a bounded outbox of its own, the lane refusals, send
// receipts, channel changes on either side, overflow, idle closes, detach and close with no
// waiting poll or timer left. No listener, no socket, no worker.
import { describe, expect, test } from 'bun:test';
import {
  edit,
  hello,
  TOKEN,
} from '../../../../packages/server/src/workbook-connection/__tests__/harness';
import type {
  AuditCheck,
  AuditDecision,
} from '../../../../packages/server/src/workbook-connection/watches/types';
import { fitWatchLimits } from '../host-server';
import { DEFAULT_LOOPBACK_LIMITS, loopbackLimits, type LoopbackLimits } from '../protocol';
import { flush, memoryHost } from './memory';

const TOTALS = { top: 1, left: 1, bottom: 3, right: 3 };
const watchOf = (watchId: number) => ({
  kind: 'watch',
  watchId,
  sheet: 'Items',
  range: TOTALS,
  credit: 4,
});

type Kinded = { seq: number; message: { kind: string } & Record<string, unknown> };

/** A host with watches, the audit decisions it was asked for, and its two outboxes. */
async function watched(
  options: {
    limits?: Partial<LoopbackLimits>;
    decide?: (check: AuditCheck) => AuditDecision;
    grant?: () => string | null;
  } = {}
) {
  const audits: AuditCheck[] = [];
  const decision = { decide: options.decide ?? ((): AuditDecision => 'allow') };
  const m = memoryHost(options.limits, {
    watches: {
      audit: (check) => {
        audits.push(check);
        return decision.decide(check);
      },
    },
    ...(options.grant ? { grant: options.grant } : {}),
  });
  await m.attach();
  const read = { editor: 0, watch: 0 };
  /** The answer of one poll of `lane`, which acknowledges every message read before. */
  async function poll(lane: 'editor' | 'watch', channel = 1) {
    const path = lane === 'editor' ? '/receive' : '/watch-receive';
    const res = await m.request('GET', `${path}?channel=${channel}&after=${read[lane]}`);
    await flush();
    if (!res.ended) return { res, messages: [] as Kinded[] };
    const body = res.json() as { messages?: Kinded[] };
    const messages = body.messages ?? [];
    if (messages.length) read[lane] = messages.at(-1)!.seq;
    return { res, messages };
  }
  const kinds = (list: Kinded[]) => list.map((d) => d.message.kind);
  return { m, audits, decision, poll, read, kinds };
}

describe('off by default', () => {
  test('a host without watches answers the watch routes as unknown routes, attached or not', async () => {
    const m = memoryHost();
    for (const [method, path] of [
      ['POST', '/watch-channel'],
      ['POST', '/watch-send?channel=1&seq=1'],
      ['GET', '/watch-receive?channel=1&after=0'],
    ] as const) {
      const before = await m.request(method, path);
      expect([path, before.status, before.json()]).toEqual([
        path,
        404,
        { ok: false, code: 'route' },
      ]);
    }
    await m.attach();
    const after = await m.request('POST', '/watch-channel');
    expect([after.status, after.json()]).toEqual([404, { ok: false, code: 'route' }]);
    expect(m.host.counters()).toMatchObject({ watchChannels: 0, watchSends: 0, watchPolls: 0 });
  });

  test('watches need the host decision: a malformed option is refused', () => {
    for (const watches of [null, {}, { audit: 'allow' }])
      expect(() => memoryHost(undefined, { watches: watches as never })).toThrow(TypeError);
  });

  test('the watch bounds fit the wire: messages, outbox bytes and the poll answer', () => {
    expect(fitWatchLimits(DEFAULT_LOOPBACK_LIMITS)).toEqual({
      maxWatches: 10,
      inflightBytes: 256 * 1024,
      pageBytes: 128 * 1024,
    });
    const small = loopbackLimits({
      maxOutboxMessages: 20,
      maxOutboxBytes: 4000,
      maxReplyBytes: 1000,
    });
    expect(fitWatchLimits(small, { maxWatches: 1, readRetries: 1 })).toEqual({
      maxWatches: 1,
      readRetries: 1,
      inflightBytes: 2000,
      pageBytes: 455,
    });
    expect(fitWatchLimits(small)).toMatchObject({ maxWatches: 3 });
    // An outbox too small for one watch refuses watches when the host is made.
    expect(() => fitWatchLimits(loopbackLimits({ maxOutboxMessages: 7 }))).toThrow(RangeError);
    expect(() =>
      memoryHost({ maxOutboxMessages: 7 }, { watches: { audit: () => 'allow' } })
    ).toThrow(RangeError);
  });
});

describe('the watch channel', () => {
  test('watch-ready, a delivery, and an editor write: each message only on its own channel', async () => {
    const w = await watched();
    expect(await w.m.watchChannel()).toBe(1);
    expect(w.kinds((await w.poll('watch')).messages)).toEqual(['watch-ready']);
    const sent = await w.m.request('POST', '/watch-send?channel=1&seq=1', watchOf(1));
    expect(sent.json()).toEqual({ ok: true });
    const first = (await w.poll('watch')).messages;
    expect(first).toMatchObject([
      { seq: 2, message: { kind: 'watch-page', channel: 1, watchId: 1, revision: 1, last: true } },
    ]);
    // The editor channel: a write gives its receipt there, and the watch its new delivery here.
    expect(await w.m.channel()).toBe(1);
    await w.m.request('POST', '/send?channel=1&seq=1', hello());
    await w.m.request('POST', '/send?channel=1&seq=2', edit(1, 1));
    const editor = w.kinds((await w.poll('editor')).messages);
    expect(editor).toEqual(['opened', 'receipt']);
    expect(w.kinds((await w.poll('watch')).messages)).toEqual(['watch-stale', 'watch-page']);
    // Audit decisions for each request, read and delivery; no grant on the wire.
    expect(new Set(w.audits.map((a) => a.stage))).toEqual(new Set(['request', 'read', 'delivery']));
    expect(JSON.stringify(w.m.host.counters())).not.toContain(TOKEN);
    expect(w.m.host.counters()).toMatchObject({ watchChannels: 1, watchSends: 1, sends: 2 });
  });

  test('a repeated send is taken once and receipted as a duplicate', async () => {
    const w = await watched();
    await w.m.watchChannel();
    await w.poll('watch');
    await w.m.request('POST', '/watch-send?channel=1&seq=1', watchOf(1));
    const again = await w.m.request('POST', '/watch-send?channel=1&seq=1', watchOf(1));
    expect(again.json()).toEqual({ ok: true, duplicate: true });
    const gap = await w.m.request('POST', '/watch-send?channel=1&seq=3', watchOf(2));
    expect([gap.status, gap.json()]).toEqual([409, { ok: false, code: 'sequence' }]);
    expect(w.kinds((await w.poll('watch')).messages)).toEqual(['watch-page']);
    expect(w.m.host.counters()).toMatchObject({ watchSends: 1, watchDuplicateSends: 1 });
  });

  test('each channel refuses the other channel’s messages', async () => {
    const w = await watched();
    await w.m.channel();
    await w.m.watchChannel();
    for (const message of [watchOf(1), { kind: 'unwatch', watchId: 1 }]) {
      const res = await w.m.request('POST', '/send?channel=1&seq=1', message);
      expect([res.status, res.json()]).toEqual([400, { ok: false, code: 'lane' }]);
    }
    for (const message of [hello(), { kind: 'watch-page' }, {}, [watchOf(1)]]) {
      const res = await w.m.request('POST', '/watch-send?channel=1&seq=1', message);
      expect([res.status, res.json()]).toEqual([400, { ok: false, code: 'lane' }]);
    }
    expect(w.m.host.counters()).toMatchObject({ sends: 0, watchSends: 0 });
    // The refused number is still free on both channels.
    expect((await w.m.request('POST', '/send?channel=1&seq=1', hello())).status).toBe(200);
    expect((await w.m.request('POST', '/watch-send?channel=1&seq=1', watchOf(1))).status).toBe(200);
  });
});

describe('authority', () => {
  test('a withheld audit decision refuses the watch; a revoked one denies the watch channel only', async () => {
    const w = await watched({ decide: (c) => (c.stage === 'request' ? 'deny' : 'allow') });
    await w.m.watchChannel();
    await w.poll('watch');
    await w.m.request('POST', '/watch-send?channel=1&seq=1', watchOf(1));
    expect((await w.poll('watch')).messages).toMatchObject([
      { message: { kind: 'watch-refused', watchId: 1, code: 'forbidden' } },
    ]);
    w.decision.decide = (c) => (c.stage === 'delivery' ? 'revoked' : 'allow');
    await w.m.request('POST', '/watch-send?channel=1&seq=2', watchOf(2));
    expect((await w.poll('watch')).messages).toMatchObject([
      { message: { kind: 'watch-denied', code: 'revoked' } },
    ]);
    // The editor channel goes on.
    await w.m.channel();
    await w.m.request('POST', '/send?channel=1&seq=1', hello());
    expect(w.kinds((await w.poll('editor')).messages)).toEqual(['opened']);
  });

  test('a session without its grant denies watches, whatever the audit decision', async () => {
    const box = { grant: TOKEN as string | null };
    const w = await watched({ grant: () => box.grant });
    await w.m.watchChannel();
    await w.poll('watch');
    box.grant = null;
    await w.m.request('POST', '/watch-send?channel=1&seq=1', watchOf(1));
    expect((await w.poll('watch')).messages).toMatchObject([
      { message: { kind: 'watch-denied', code: 'unauthorized' } },
    ]);
    expect(w.audits.map((a) => a.stage)).toEqual(['request']);
  });
});

describe('channel changes and cleanup', () => {
  test('a new watch channel answers the older poll and leaves the editor channel alone', async () => {
    const w = await watched();
    await w.m.channel();
    await w.m.watchChannel();
    await w.poll('watch');
    const waiting = await w.m.request('GET', `/watch-receive?channel=1&after=${w.read.watch}`);
    expect(waiting.ended).toBe(false);
    const editorWaiting = await w.m.request('GET', '/receive?channel=1&after=0');
    expect(editorWaiting.ended).toBe(false);
    expect(await w.m.watchChannel()).toBe(2);
    expect([waiting.status, waiting.json()]).toEqual([410, { ok: false, code: 'channel-closed' }]);
    expect(editorWaiting.ended).toBe(false);
    const old = await w.m.request('GET', '/watch-receive?channel=1&after=0');
    expect([old.status, old.json()]).toEqual([410, { ok: false, code: 'channel-closed' }]);
    w.read.watch = 0;
    expect((await w.poll('watch', 2)).messages).toMatchObject([
      { seq: 1, message: { kind: 'watch-ready', channel: 2 } },
    ]);
    // A new editor channel leaves the watch channel alone too.
    const watchWaiting = await w.m.request('GET', `/watch-receive?channel=2&after=${w.read.watch}`);
    expect(await w.m.channel()).toBe(2);
    expect(editorWaiting.status).toBe(410);
    expect(watchWaiting.ended).toBe(false);
    expect(w.m.host.counters()).toMatchObject({ watchChannelsClosed: 1, channelsClosed: 1 });
  });

  test('a watch channel with no poll closes on its own idle time; the editor channel stays', async () => {
    const w = await watched();
    await w.m.channel();
    await w.m.watchChannel();
    const editorWaiting = await w.m.request('GET', '/receive?channel=1&after=0');
    w.m.timers.advance(DEFAULT_LOOPBACK_LIMITS.idleMs);
    await flush();
    expect(w.m.host.counters()).toMatchObject({ watchIdleCloses: 1, idleCloses: 0 });
    // The editor's poll expires before the watch idle interval. Its channel
    // remains open and accepts the next poll.
    expect(editorWaiting.json()).toEqual({ ok: true, messages: [] });
    const again = await w.m.request('GET', '/receive?channel=1&after=0');
    expect(again.ended).toBe(false);
    const gone = await w.m.request('GET', '/watch-receive?channel=1&after=0');
    expect(gone.json()).toEqual({ ok: false, code: 'channel-closed' });
  });

  test('an outbox overflow drops the watch channel as a capacity drop, not the editor channel', async () => {
    const w = await watched({ limits: { maxOutboxBytes: 300 } });
    await w.m.channel();
    await w.m.watchChannel();
    // No watch poll: watch-ready and the first page do not fit 300 bytes.
    await w.m.request('POST', '/watch-send?channel=1&seq=1', watchOf(1));
    await flush();
    expect(w.m.host.counters()).toMatchObject({ watchOverflows: 1, overflows: 0 });
    const res = await w.m.request('GET', '/watch-receive?channel=1&after=0');
    expect([res.status, res.json()]).toEqual([410, { ok: false, code: 'overflow' }]);
    await w.m.request('POST', '/send?channel=1&seq=1', hello());
    expect(w.kinds((await w.poll('editor')).messages)).toEqual(['opened']);
  });

  test('a detach and a close end both channels with no waiting poll or timer', async () => {
    const w = await watched();
    await w.m.channel();
    await w.m.watchChannel();
    await w.poll('watch');
    const editorWaiting = await w.m.request('GET', '/receive?channel=1&after=0');
    const watchWaiting = await w.m.request('GET', `/watch-receive?channel=1&after=${w.read.watch}`);
    await w.m.request('POST', '/detach');
    expect([editorWaiting.status, watchWaiting.status]).toEqual([410, 410]);
    expect(w.m.host.counters()).toMatchObject({ channelsClosed: 1, watchChannelsClosed: 1 });
    await w.m.host.close();
    expect(w.m.timers.pending).toBe(0);
    const v = await watched();
    await v.m.watchChannel();
    await v.poll('watch');
    const waiting = await v.m.request('GET', `/watch-receive?channel=1&after=${v.read.watch}`);
    await v.m.host.close();
    expect(waiting.status).toBe(410);
    expect(v.m.timers.pending).toBe(0);
  });
});
