/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Fail-closed validation of the worker transport (server-workbook-calculation task 1.3, design
// section 6). A raw peer writes trusted synthetic frames that break one rule each.
import { describe, expect, test } from 'bun:test';
import { InFlightBudget } from '../budget';
import { createManualClock } from '../clock';
import { createTransportConnection } from '../connection';
import type { IncomingRequest } from '../exchange';
import { type FrameHeader, cancelPayload, encodeHeader, openPayload } from '../frame';
import { createMemoryLinkPair } from '../memory-link';
import type { CloseReason } from '../types';
import { bytes, limitsOf, rawPeer, rig, text } from './harness';

/** A responder and a raw initiator. The responder's hello and credit are already flushed. */
async function rawRig() {
  const limits = limitsOf();
  const clock = createManualClock();
  const budget = new InFlightBudget();
  const pair = createMemoryLinkPair();
  const requests: IncomingRequest[] = [];
  const created = createTransportConnection({
    role: 'responder',
    link: pair.b,
    limits,
    budget,
    clock,
    validateMetadata: () => true,
    onRequest: (request) => requests.push(request),
  });
  if (!created.ok) throw new Error(created.reason);
  const raw = rawPeer(pair.a, limits);
  await pair.settle();
  return { limits, clock, budget, pair, requests, responder: created.value, raw };
}

const open = (
  exchange: number,
  metadata = text('m'),
  bound = 64
): [Omit<FrameHeader, 'length'>, Uint8Array] => [
  { kind: 'open', channel: 1, exchange, seq: 0 },
  openPayload(bound, metadata),
];

async function closesWith(
  reason: CloseReason,
  act: (r: Awaited<ReturnType<typeof rawRig>>) => void
): Promise<Awaited<ReturnType<typeof rawRig>>> {
  const r = await rawRig();
  act(r);
  await r.pair.settle();
  expect(await r.responder.closed).toMatchObject({ reason });
  expect(r.budget.counters()).toMatchObject({ reservedBytes: 0, chargedBytes: 0 });
  return r;
}

describe('protocol faults close the connection', () => {
  test('a bad magic', async () => {
    await closesWith('protocol-error', (r) => r.raw.sendRaw(new Uint8Array(20)));
  });

  test('another protocol version', async () => {
    await closesWith('version-mismatch', (r) => {
      const header = encodeHeader({ kind: 'hello', channel: 0, exchange: 0, seq: 0, length: 8 });
      header[2] = 2;
      r.raw.sendRaw(header);
    });
  });

  test('a frame before hello', async () => {
    await closesWith('protocol-error', (r) => r.raw.send(...open(1)));
  });

  test('the same role or other limits', async () => {
    await closesWith('limits-mismatch', (r) => r.raw.hello('responder'));
    await closesWith('limits-mismatch', (r) => r.raw.hello('initiator', 12345));
  });

  test('a page beyond the consumer credit, before its payload is allocated', async () => {
    const r = await closesWith('protocol-error', (r) => {
      r.raw.hello();
      r.raw.send(...open(1));
      // Job credit is two frames. The open frame takes one and its returned credit is not yet
      // at the peer, so the second data page breaks the window.
      for (let seq = 1; seq <= 2; seq += 1)
        r.raw.send({ kind: 'data', channel: 1, exchange: 1, seq }, bytes(16));
    });
    expect(r.responder.counters().pagesReceived).toBe(1);
  });

  test('oversized metadata, decided from the header alone', async () => {
    await closesWith('protocol-error', (r) => {
      r.raw.hello();
      // Only the header is sent: the payload never arrives, and the close does not wait for it.
      r.raw.sendRaw(
        encodeHeader({ kind: 'open', channel: 1, exchange: 1, seq: 0, length: 4 + 33 })
      );
    });
  });

  test('a page above the channel page size', async () => {
    await closesWith('protocol-error', (r) => {
      r.raw.hello();
      r.raw.send(...open(1));
      r.raw.sendRaw(encodeHeader({ kind: 'data', channel: 1, exchange: 1, seq: 1, length: 17 }));
    });
  });

  test('a page out of sequence', async () => {
    await closesWith('protocol-error', (r) => {
      r.raw.hello();
      r.raw.send(...open(1));
      r.raw.send({ kind: 'data', channel: 1, exchange: 1, seq: 2 }, bytes(4));
    });
  });

  test('a body above its declared bound', async () => {
    await closesWith('protocol-error', (r) => {
      r.raw.hello();
      r.raw.send(...open(1, text('m'), 10));
      r.raw.send({ kind: 'data', channel: 1, exchange: 1, seq: 1 }, bytes(11));
    });
  });

  test('an exchange number that skips ahead', async () => {
    await closesWith('protocol-error', (r) => {
      r.raw.hello();
      r.raw.send(...open(2));
    });
  });

  test('more open exchanges than the limit', async () => {
    await closesWith('protocol-error', (r) => {
      r.raw.hello();
      // The limit is two. The job window credits two frames, and the edit window one more.
      r.raw.send(...open(1));
      r.raw.send(...open(2));
      r.raw.send({ kind: 'open', channel: 2, exchange: 3, seq: 0 }, openPayload(0, text('m')));
    });
  });

  test('an acknowledgement for an exchange that never existed', async () => {
    await closesWith('protocol-error', (r) => {
      r.raw.hello();
      r.raw.send({ kind: 'ack', channel: 1, exchange: 9, seq: 0 }, Uint8Array.of(1));
    });
  });

  test('an unknown cancel reason or a second cancel', async () => {
    await closesWith('protocol-error', (r) => {
      r.raw.hello();
      r.raw.send(...open(1));
      r.raw.send({ kind: 'cancel', channel: 1, exchange: 1, seq: 0 }, Uint8Array.of(99));
    });
    await closesWith('protocol-error', (r) => {
      r.raw.hello();
      r.raw.send(...open(1));
      r.raw.send({ kind: 'cancel', channel: 1, exchange: 1, seq: 0 }, cancelPayload('cancelled'));
      r.raw.send({ kind: 'cancel', channel: 1, exchange: 1, seq: 0 }, cancelPayload('cancelled'));
    });
  });

  test('credit above the window', async () => {
    await closesWith('protocol-error', (r) => {
      r.raw.hello();
      r.raw.send({ kind: 'credit', channel: 2, exchange: 0, seq: 0 }, Uint8Array.of(0, 0, 0, 2));
    });
  });

  test('a nonzero reserved byte', async () => {
    await closesWith('protocol-error', (r) => {
      r.raw.hello();
      const header = encodeHeader({ kind: 'end', channel: 1, exchange: 1, seq: 1, length: 0 });
      header[6] = 1;
      r.raw.sendRaw(header);
    });
  });
});

describe('late frames are dropped, not trusted', () => {
  test('pages after a refusal return their credit', async () => {
    const r = await rawRig();
    r.raw.hello();
    r.raw.send(...open(1));
    await r.pair.settle();
    r.requests[0].refuse();
    await r.pair.settle();
    expect(r.raw.received.some((frame) => frame.kind === 'cancel')).toBe(true);
    for (let seq = 1; seq <= 4; seq += 1) {
      r.raw.send({ kind: 'data', channel: 1, exchange: 1, seq }, bytes(16));
      await r.pair.settle();
    }
    r.raw.send({ kind: 'end', channel: 1, exchange: 1, seq: 5 });
    await r.pair.settle();
    // Four pages crossed a two-page window: each dropped page returned its credit at once.
    expect(r.responder.state).toBe('open');
    expect(r.responder.counters()).toMatchObject({
      droppedPages: 4,
      lateFrames: 1,
      bufferedBytes: 0,
    });
  });
});

describe('metadata and body validation', () => {
  test('the validator refuses before the handler runs', async () => {
    let calls = 0;
    const t = rig({
      validate: ({ direction, bytes: metadata }) => direction === 'reply' || metadata[0] === 0x6f,
      onRequest: () => {
        calls += 1;
      },
    });
    const refused = t.initiator.request({ channel: 'job', metadata: text('x'), body: bytes(64) });
    if (!refused.ok) throw new Error(refused.reason);
    await t.pair.settle();
    expect(await refused.value.reply).toEqual({ ok: false, reason: 'metadata-invalid' });
    expect(calls).toBe(0);
    expect(t.responder.counters()).toMatchObject({
      metadataRefusals: 1,
      bufferedBytes: 0,
      metadataBytes: 0,
    });
    expect(t.responder.state).toBe('open');
  });

  test('a throwing validator refuses too', async () => {
    const t = rig({
      validate: () => {
        throw new Error('synthetic');
      },
    });
    const sent = t.initiator.request({ channel: 'edit', metadata: text('o') });
    if (!sent.ok) throw new Error(sent.reason);
    await t.pair.settle();
    expect(await sent.value.reply).toEqual({ ok: false, reason: 'metadata-invalid' });
  });

  test('an invalid reply is cancelled by the initiator', async () => {
    const t = rig({ validate: ({ direction }) => direction === 'request' });
    const sent = t.initiator.request({ channel: 'job', metadata: text('o') });
    if (!sent.ok) throw new Error(sent.reason);
    await t.pair.settle();
    t.requests[0].respond({ metadata: text('bad'), body: bytes(48) });
    await t.pair.settle();
    expect(await sent.value.reply).toEqual({ ok: false, reason: 'metadata-invalid' });
    expect(await sent.value.settled).toMatchObject({
      result: 'cancelled',
      reason: 'metadata-invalid',
    });
    expect(t.initiator.counters().bufferedBytes).toBe(0);
  });

  test('local refusals send nothing', async () => {
    const t = rig();
    await t.pair.settle();
    const before = t.toResponder.length;
    expect(t.initiator.request({ channel: 'job', metadata: new Uint8Array(33) })).toEqual({
      ok: false,
      reason: 'metadata-too-large',
    });
    expect(
      t.initiator.request({ channel: 'edit', metadata: text('m'), body: new Uint8Array(513) })
    ).toEqual({
      ok: false,
      reason: 'body-too-large',
    });
    expect(
      t.initiator.request({
        channel: 'job',
        metadata: text('m'),
        body: { maxBytes: -1, chunks: [] },
      })
    ).toEqual({ ok: false, reason: 'invalid-request' });
    expect(t.initiator.request({ channel: 'pivot' as 'job', metadata: text('m') })).toEqual({
      ok: false,
      reason: 'invalid-request',
    });
    expect(t.initiator.request({ channel: 'job', metadata: text('m'), ordinal: 0 })).toEqual({
      ok: false,
      reason: 'invalid-request',
    });
    expect(t.responder.request({ channel: 'job', metadata: text('m') })).toEqual({
      ok: false,
      reason: 'wrong-role',
    });
    expect(t.initiator.request({ channel: 'job', metadata: text('1') }).ok).toBe(true);
    expect(t.initiator.request({ channel: 'job', metadata: text('2') }).ok).toBe(true);
    expect(t.initiator.request({ channel: 'job', metadata: text('3') })).toEqual({
      ok: false,
      reason: 'exchange-limit',
    });
    expect(t.initiator.counters().localRefusals).toBe(6);
    expect(t.toResponder.length).toBe(before);
  });

  test('a connection without a validator or handler cannot exist', () => {
    const t = rig();
    const base = { link: t.pair.a, limits: t.limits, budget: t.budget, clock: t.clock };
    expect(
      createTransportConnection({
        ...base,
        role: 'initiator',
        validateMetadata: undefined as never,
      })
    ).toEqual({ ok: false, reason: 'invalid-options' });
    expect(
      createTransportConnection({ ...base, role: 'responder', validateMetadata: () => true })
    ).toEqual({
      ok: false,
      reason: 'invalid-options',
    });
  });
});

describe('source faults', () => {
  test('a reply source that yields more than its bound is refused', async () => {
    const t = rig();
    const sent = t.initiator.request({ channel: 'job', metadata: text('o') });
    if (!sent.ok) throw new Error(sent.reason);
    await t.pair.settle();
    t.requests[0].respond({
      metadata: text('r'),
      body: { maxBytes: 20, chunks: [bytes(16), bytes(16)] },
    });
    await t.pair.settle();
    const reply = await sent.value.reply;
    if (!reply.ok) throw new Error(reply.reason);
    expect(await sent.value.settled).toMatchObject({ result: 'refused', reason: 'body-too-large' });
    expect(t.initiator.counters().bufferedBytes).toBe(0);
  });

  test('a throwing request source cancels the exchange', async () => {
    let aborted = 0;
    const t = rig({
      onRequest: (request) =>
        request.signal.addEventListener('abort', () => {
          aborted += 1;
          request.acknowledgeCancel();
        }),
    });
    async function* failing() {
      yield bytes(16);
      throw new Error('synthetic');
    }
    const sent = t.initiator.request({
      channel: 'job',
      metadata: text('o'),
      body: { maxBytes: 64, chunks: failing() },
    });
    if (!sent.ok) throw new Error(sent.reason);
    await t.pair.settle();
    expect(aborted).toBe(1);
    expect(await sent.value.settled).toMatchObject({
      result: 'cancelled',
      reason: 'handler-failed',
    });
  });

  test('a throwing handler refuses the request', async () => {
    const t = rig({
      onRequest: () => {
        throw new Error('synthetic');
      },
    });
    const sent = t.initiator.request({ channel: 'edit', metadata: text('o') });
    if (!sent.ok) throw new Error(sent.reason);
    await t.pair.settle();
    expect(await sent.value.reply).toEqual({ ok: false, reason: 'handler-failed' });
  });
});

describe('observers', () => {
  test('a failing outcome observer changes no result', async () => {
    const t = rig();
    const limits = t.limits;
    const pair = createMemoryLinkPair();
    const clock = createManualClock();
    const budget = new InFlightBudget();
    const initiator = createTransportConnection({
      role: 'initiator',
      link: pair.a,
      limits,
      budget,
      clock,
      validateMetadata: () => true,
      onOutcome: () => {
        throw new Error('synthetic');
      },
    });
    const responder = createTransportConnection({
      role: 'responder',
      link: pair.b,
      limits,
      budget,
      clock,
      validateMetadata: () => true,
      onRequest: (request) => request.respond({ metadata: text('r') }),
    });
    if (!initiator.ok || !responder.ok) throw new Error('refused');
    const sent = initiator.value.request({ channel: 'edit', metadata: text('o') });
    if (!sent.ok) throw new Error(sent.reason);
    await pair.settle();
    const reply = await sent.value.reply;
    if (!reply.ok) throw new Error(reply.reason);
    const end = reply.value.next();
    await pair.settle();
    expect(await end).toEqual({ kind: 'end' });
    await pair.settle();
    expect((await sent.value.settled).result).toBe('completed');
    expect(initiator.value.counters().observerFailures).toBe(1);
  });
});
