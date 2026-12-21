/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Owner callbacks, pending reads, deadlines and pulls of the worker transport
// (server-workbook-calculation task 1.3, design section 6). Trusted fakes only.
import { afterEach, beforeEach, describe, expect, test } from 'bun:test';
import { InFlightBudget } from '../budget';
import { createManualClock } from '../clock';
import { createTransportConnection } from '../connection';
import type { TransportConnectionOptions } from '../connection-parts';
import type { IncomingRequest } from '../exchange';
import { cancelPayload, creditPayload, openPayload } from '../frame';
import { collectBody } from '../incoming';
import { createMemoryLinkPair } from '../memory-link';
import { bytes, limitsOf, rawPeer, rig, text } from './harness';

const escaped: string[] = [];
const onUnhandled = (error: unknown) => escaped.push(`rejection: ${String(error)}`);
const onUncaught = (error: unknown) => escaped.push(`exception: ${String(error)}`);
beforeEach(() => {
  escaped.length = 0;
  process.on('unhandledRejection', onUnhandled);
  process.on('uncaughtException', onUncaught);
});
afterEach(() => {
  process.off('unhandledRejection', onUnhandled);
  process.off('uncaughtException', onUncaught);
  // Nothing may escape a transport callback in any test of this file.
  expect(escaped).toEqual([]);
});

/** A real responder with exchange 1 open from a raw initiator. */
async function responder(onRequest: TransportConnectionOptions['onRequest']) {
  const limits = limitsOf();
  const clock = createManualClock();
  const budget = new InFlightBudget();
  const pair = createMemoryLinkPair();
  const created = createTransportConnection({
    role: 'responder',
    link: pair.b,
    limits,
    budget,
    clock,
    validateMetadata: () => true,
    onRequest,
  });
  if (!created.ok) throw new Error(created.reason);
  const raw = rawPeer(pair.a, limits);
  await pair.settle();
  raw.hello();
  for (const channel of [1, 2, 3]) {
    raw.send({ kind: 'credit', channel, exchange: 0, seq: 0 }, creditPayload(1));
  }
  raw.send({ kind: 'open', channel: 1, exchange: 1, seq: 0 }, openPayload(16, text('m')));
  await pair.settle();
  return { clock, budget, pair, raw, connection: created.value };
}

describe('a page and the end of its exchange in one turn', () => {
  test('a pending collectBody returns cancelled instead of reading a released page', async () => {
    const results: unknown[] = [];
    const r = await responder(async (request) => {
      request.onCancel(() => request.acknowledgeCancel());
      results.push(await collectBody(request.body, 16));
    });
    r.raw.send({ kind: 'data', channel: 1, exchange: 1, seq: 1 }, bytes(3));
    r.raw.send({ kind: 'cancel', channel: 1, exchange: 1, seq: 0 }, cancelPayload('cancelled'));
    // One delivery: the page wakes the read, then the cancel ends the exchange before the read
    // resumes.
    r.pair.deliver();
    await r.pair.settle();
    expect(results).toEqual([{ ok: false, reason: 'cancelled' }]);
    expect(r.connection.counters()).toMatchObject({ cancelAcksSent: 1, bufferedBytes: 0 });
    expect(r.budget.counters().chargedBytes).toBe(0);
  });

  test('a local close in the same turn ends the pending read', async () => {
    const results: unknown[] = [];
    const r = await responder(async (request) => {
      results.push(await collectBody(request.body, 16));
    });
    r.raw.send({ kind: 'data', channel: 1, exchange: 1, seq: 1 }, bytes(3));
    r.pair.deliver();
    r.connection.close();
    await r.pair.settle();
    expect(results).toEqual([{ ok: false, reason: 'connection-closed' }]);
    expect(r.budget.counters()).toMatchObject({ reservedBytes: 0, chargedBytes: 0 });
  });

  test('a page awaited before the abort stays readable and its credit returns', async () => {
    let read: Awaited<ReturnType<IncomingRequest['body']['next']>> | null = null;
    const r = await responder(async (request) => {
      read = await request.body.next();
    });
    r.raw.send({ kind: 'data', channel: 1, exchange: 1, seq: 1 }, bytes(3));
    await r.pair.settle();
    r.connection.close();
    await r.pair.settle();
    const page = read as unknown as {
      kind: 'page';
      page: { bytes: Uint8Array; release(): boolean };
    };
    expect(page.kind).toBe('page');
    expect(page.page.bytes).toEqual(bytes(3));
    expect(page.page.release()).toBe(false);
  });
});

describe('owner callbacks never escape', () => {
  test('a rejected request handler refuses the request', async () => {
    const r = await responder(async () => {
      throw new Error('synthetic');
    });
    await r.pair.settle();
    expect(r.connection.counters()).toMatchObject({ handlerFailures: 1, exchangesRefused: 1 });
    expect(r.raw.received.some((frame) => frame.kind === 'cancel')).toBe(true);
  });

  test('failing cancel listeners count failures, and a late listener still runs', async () => {
    let late = 0;
    let pending: IncomingRequest | null = null;
    const r = await responder((request) => {
      pending = request;
      request.onCancel(() => {
        throw new Error('synthetic');
      });
      request.onCancel(async () => {
        throw new Error('synthetic');
      });
    });
    await r.pair.settle();
    r.raw.send({ kind: 'cancel', channel: 1, exchange: 1, seq: 0 }, cancelPayload('cancelled'));
    await r.pair.settle();
    const request = pending as unknown as IncomingRequest;
    request.onCancel(() => {
      late += 1;
      request.acknowledgeCancel();
    });
    await r.pair.settle();
    expect(late).toBe(1);
    expect(r.connection.counters()).toMatchObject({ handlerFailures: 2, cancelAcksSent: 1 });
  });

  test('rejected outcome and close observers count failures only', async () => {
    const pair = createMemoryLinkPair();
    const budget = new InFlightBudget();
    const created = createTransportConnection({
      role: 'initiator',
      link: pair.a,
      limits: limitsOf(),
      budget,
      clock: createManualClock(),
      validateMetadata: () => true,
      onOutcome: async () => {
        throw new Error('synthetic');
      },
      onClose: () => Promise.reject(new Error('synthetic')),
    });
    if (!created.ok) throw new Error(created.reason);
    // A raw peer reads the close frame, so the close completes.
    rawPeer(pair.b, limitsOf());
    const sent = created.value.request({ channel: 'edit', metadata: text('o') });
    if (!sent.ok) throw new Error(sent.reason);
    sent.value.cancel();
    created.value.close();
    await pair.settle();
    expect(created.value.counters().observerFailures).toBe(2);
    expect(budget.counters().reservedBytes).toBe(0);
  });
});

describe('cancellation acknowledgement', () => {
  test('an explicit acknowledgement from an abort listener sends one acknowledgement', async () => {
    const t = rig({
      onRequest: (request) => {
        request.signal.addEventListener('abort', () => request.acknowledgeCancel());
        request.respond({ metadata: text('r'), body: bytes(48) });
      },
    });
    const sent = t.initiator.request({ channel: 'job', metadata: text('b') });
    if (!sent.ok) throw new Error(sent.reason);
    await t.pair.settle();
    expect(sent.value.cancel()).toBe(true);
    await t.pair.settle();
    expect(t.responder.counters().cancelAcksSent).toBe(1);
    expect(t.initiator.counters()).toMatchObject({ cancelAcksReceived: 1, lateFrames: 0 });
    expect((await sent.value.settled).result).toBe('cancelled');
  });
});

describe('consumer deadline', () => {
  test('releasing a younger page does not extend the oldest page deadline', async () => {
    const t = rig({ initiatorTimeouts: { blockedReceiverMs: 5_000 } });
    const sent = t.initiator.request({ channel: 'job', metadata: text('a'), body: bytes(48) });
    if (!sent.ok) throw new Error(sent.reason);
    await t.pair.settle();
    const request = t.requests[0];
    const first = await request.body.next();
    const second = await request.body.next();
    if (first.kind !== 'page' || second.kind !== 'page') throw new Error('pages');
    t.clock.advance(900);
    expect(second.page.release()).toBe(true);
    await t.pair.settle();
    t.clock.advance(100);
    await t.pair.settle();
    expect(t.responder.counters().consumerBlockedCancels).toBe(1);
    expect(await sent.value.settled).toMatchObject({
      reason: 'consumer-blocked',
      endedAtMs: 1_000,
    });
  });
});

describe('outgoing pulls', () => {
  test('a channel pulls no more chunks than its credit', async () => {
    const t = rig();
    const pulls = [0, 0];
    const gates = [0, 1].map(() => {
      let open: () => void = () => undefined;
      const wait = new Promise<void>((resolve) => {
        open = resolve;
      });
      return { open, wait };
    });
    async function* source(index: number) {
      pulls[index] += 1;
      await gates[index].wait;
      yield bytes(16, index);
    }
    for (const index of [0, 1]) {
      const sent = t.initiator.request({
        channel: 'edit',
        metadata: text('b'),
        body: { maxBytes: 16, chunks: source(index) },
      });
      if (!sent.ok) throw new Error(sent.reason);
    }
    await t.pair.settle();
    // The edit window is one page. Both open frames went out, one credit came back for each,
    // and only one source is pulled while that credit is claimed.
    expect(t.limits.channels.edit.windowPages).toBe(1);
    expect(pulls).toEqual([1, 0]);
    gates[0].open();
    gates[1].open();
    await t.pair.settle();
    const bodies = t.requests.map((request) => collectBody(request.body, 16));
    await t.pair.settle();
    for (const body of await Promise.all(bodies)) expect(body.ok).toBe(true);
    expect(pulls).toEqual([1, 1]);
  });
});
