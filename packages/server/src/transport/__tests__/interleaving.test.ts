/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Local state changes between two fragments of one frame (server-workbook-calculation task 1.3,
// design section 6). A raw peer splits a valid page or open frame. Local code refuses,
// discards, replies, cancels or closes before the payload completes. Trusted fakes only.
import { describe, expect, test } from 'bun:test';
import { InFlightBudget } from '../budget';
import { createManualClock, type TransportClock } from '../clock';
import { createTransportConnection } from '../connection';
import type { TransportConnection } from '../connection-parts';
import type { IncomingRequest, OutgoingExchange } from '../exchange';
import { creditPayload, encodeHeader, openPayload } from '../frame';
import { createMemoryLinkPair } from '../memory-link';
import type { ExchangeOutcome } from '../types';
import { bytes, limitsOf, rawPeer, rig, text } from './harness';

/** A real responder and a raw initiator with exchange 1 already open. */
async function responderRig(
  clock: TransportClock & { advance?: (ms: number) => void } = createManualClock()
) {
  const limits = limitsOf();
  const budget = new InFlightBudget();
  const pair = createMemoryLinkPair();
  const requests: IncomingRequest[] = [];
  const outcomes: ExchangeOutcome[] = [];
  const created = createTransportConnection({
    role: 'responder',
    link: pair.b,
    limits,
    budget,
    clock,
    validateMetadata: () => true,
    onRequest: (request) => requests.push(request),
    onOutcome: (outcome) => outcomes.push(outcome),
  });
  if (!created.ok) throw new Error(created.reason);
  const raw = rawPeer(pair.a, limits);
  // Flush the responder's hello and first credit before the raw peer uses any credit.
  await pair.settle();
  raw.hello();
  for (const channel of [1, 2, 3]) {
    raw.send({ kind: 'credit', channel, exchange: 0, seq: 0 }, creditPayload(1));
  }
  raw.send({ kind: 'open', channel: 1, exchange: 1, seq: 0 }, openPayload(64, text('m')));
  await pair.settle();
  const connection: TransportConnection = created.value;
  // The open exchange keeps its metadata charged (4 + 1 bytes) until it ends.
  const metadata = budget.counters().chargedBytes;
  return { limits, budget, pair, raw, requests, outcomes, connection, metadata };
}

type ResponderRig = Awaited<ReturnType<typeof responderRig>>;

/** Sends a data header for `length` bytes with only its first byte. */
function firstFragment(r: ResponderRig, exchange: number, seq: number, length = 3): void {
  r.raw.sendRaw(encodeHeader({ kind: 'data', channel: 1, exchange, seq, length }));
  r.raw.sendRaw(bytes(1));
}

/** Completes a page started by `firstFragment`. */
function restFragment(r: ResponderRig, length = 3): void {
  r.raw.sendRaw(bytes(length - 1));
}

/** The next exchange still works: a full page reaches its handler. */
async function nextExchangeWorks(r: ResponderRig, exchange: number): Promise<void> {
  r.raw.send({ kind: 'open', channel: 1, exchange, seq: 0 }, openPayload(8, text('n')));
  await r.pair.settle();
  r.raw.send({ kind: 'data', channel: 1, exchange, seq: 1 }, bytes(5));
  await r.pair.settle();
  const request = r.requests[r.requests.length - 1];
  expect(request.exchange).toBe(exchange);
  const read = await request.body.next();
  if (read.kind !== 'page') throw new Error(read.kind);
  expect(read.page.length).toBe(5);
  read.page.release();
}

describe('a local change between two fragments of a page', () => {
  test('a refusal drops the page, returns its charge and grants one credit', async () => {
    const r = await responderRig();
    firstFragment(r, 1, 1);
    await r.pair.settle();
    expect(r.metadata).toBe(5);
    expect(r.budget.counters().chargedBytes).toBe(r.metadata + 3);
    expect(r.requests[0].refuse()).toBe(true);
    await r.pair.settle();
    const credits = r.raw.received.filter((frame) => frame.kind === 'credit').length;
    restFragment(r);
    await r.pair.settle();
    expect(r.connection.state).toBe('open');
    expect(r.connection.counters()).toMatchObject({
      droppedPages: 1,
      droppedBytes: 3,
      bufferedBytes: 0,
    });
    expect(r.budget.counters().chargedBytes).toBe(0);
    // Exactly one credit frame returned the dropped page's credit.
    expect(r.raw.received.filter((frame) => frame.kind === 'credit').length).toBe(credits + 1);
    // The refusal outcome counts no page: only one byte of it had arrived.
    expect(r.outcomes[0]).toMatchObject({ result: 'refused', requestPages: 0, requestBytes: 0 });
    await nextExchangeWorks(r, 2);
  });

  test('a discard drops the page instead of delivering it', async () => {
    const r = await responderRig();
    firstFragment(r, 1, 1);
    await r.pair.settle();
    r.requests[0].body.discard();
    restFragment(r);
    r.raw.send({ kind: 'end', channel: 1, exchange: 1, seq: 2 });
    await r.pair.settle();
    expect(await r.requests[0].body.next()).toEqual({ kind: 'end' });
    expect(r.connection.counters()).toMatchObject({ droppedPages: 1, bufferedBytes: 0 });
    expect(r.budget.counters().chargedBytes).toBe(r.metadata);
  });

  test('an early reply drops the rest of the upload and still completes', async () => {
    const r = await responderRig();
    firstFragment(r, 1, 1);
    await r.pair.settle();
    expect(r.requests[0].respond({ metadata: text('early') }).ok).toBe(true);
    restFragment(r);
    await r.pair.settle();
    expect(r.raw.received.map((frame) => frame.kind)).toContain('end');
    r.raw.send({ kind: 'ack', channel: 1, exchange: 1, seq: 0 }, Uint8Array.of(1));
    await r.pair.settle();
    expect(await r.requests[0].settled).toMatchObject({ result: 'completed', requestPages: 0 });
    expect(r.connection.counters()).toMatchObject({
      droppedPages: 1,
      bufferedBytes: 0,
      metadataBytes: 0,
    });
    expect(r.budget.counters().chargedBytes).toBe(0);
  });

  test('a consumer-blocked refusal drops the partial page', async () => {
    const clock = createManualClock();
    const r = await responderRig(clock);
    r.raw.send({ kind: 'data', channel: 1, exchange: 1, seq: 1 }, bytes(4));
    await r.pair.settle();
    // The partial frame starts 500 ms after the held page, so only the consumer deadline is due
    // at 1,000 ms. It refuses the exchange while the frame is incomplete.
    clock.advance(500);
    firstFragment(r, 1, 2);
    await r.pair.settle();
    clock.advance(500);
    expect(r.connection.counters().consumerBlockedCancels).toBe(1);
    restFragment(r);
    await r.pair.settle();
    expect(r.connection.counters()).toMatchObject({
      consumerBlockedCancels: 1,
      droppedPages: 1,
      bufferedBytes: 0,
    });
    expect(r.budget.counters().chargedBytes).toBe(0);
    expect(r.connection.state).toBe('open');
  });

  test('a close between fragments releases the partial charge and ignores the rest', async () => {
    const r = await responderRig();
    firstFragment(r, 1, 1);
    await r.pair.settle();
    r.connection.close();
    restFragment(r);
    await r.pair.settle();
    expect(await r.connection.closed).toMatchObject({ reason: 'local-close' });
    expect(r.budget.counters()).toMatchObject({ reservedBytes: 0, chargedBytes: 0 });
  });
});

describe('partial frame deadline', () => {
  test('a peer that stops inside a frame is disconnected', async () => {
    const clock = createManualClock();
    const r = await responderRig(clock);
    firstFragment(r, 1, 1);
    await r.pair.settle();
    clock.advance(999);
    expect(r.connection.state).toBe('open');
    // More bytes of the same frame do not extend its deadline.
    r.raw.sendRaw(bytes(1));
    await r.pair.settle();
    clock.advance(1);
    expect(await r.connection.closed).toMatchObject({ reason: 'peer-blocked', atMs: 1_000 });
    expect(r.budget.counters()).toMatchObject({ reservedBytes: 0, chargedBytes: 0 });
  });

  test('frames that complete in time never trip it, even when chunks split them', async () => {
    const clock = createManualClock();
    const r = await responderRig(clock);
    const frames: number[] = [];
    for (let seq = 1; seq <= 6; seq += 1) {
      frames.push(
        ...encodeHeader({ kind: 'data', channel: 1, exchange: 1, seq, length: 2 }),
        ...bytes(2, seq)
      );
    }
    const stream = Uint8Array.from(frames);
    let offset = 0;
    // Every chunk ends five bytes into the next frame's header, so the decoder is never idle
    // between chunks. Six frames take 3,600 ms in total, but each completes within 600 ms.
    for (let frame = 1; frame <= 7; frame += 1) {
      const end = Math.min(stream.length, frame * 22 + 5);
      r.raw.sendRaw(stream.subarray(offset, end));
      offset = end;
      await r.pair.settle();
      if (frame > 1) {
        const read = await r.requests[0].body.next();
        if (read.kind !== 'page') throw new Error(read.kind);
        read.page.release();
        await r.pair.settle();
      }
      clock.advance(600);
    }
    expect(r.connection.state).toBe('open');
    expect(r.connection.counters().pagesReceived).toBe(6);
  });
});

describe('initiator: a local cancel between two fragments of a reply', () => {
  async function initiatorRig() {
    const limits = limitsOf();
    const clock = createManualClock();
    const budget = new InFlightBudget();
    const pair = createMemoryLinkPair();
    const created = createTransportConnection({
      role: 'initiator',
      link: pair.a,
      limits,
      budget,
      clock,
      validateMetadata: () => true,
    });
    if (!created.ok) throw new Error(created.reason);
    const raw = rawPeer(pair.b, limits);
    await pair.settle();
    raw.hello('responder');
    for (const channel of [1, 2, 3]) {
      raw.send({ kind: 'credit', channel, exchange: 0, seq: 0 }, creditPayload(1));
    }
    const sent = created.value.request({ channel: 'job', metadata: text('q') });
    if (!sent.ok) throw new Error(sent.reason);
    await pair.settle();
    return { budget, pair, raw, connection: created.value, sent: sent.value as OutgoingExchange };
  }

  test('a partial reply open frame is dropped and the cancellation completes', async () => {
    const t = await initiatorRig();
    const open = openPayload(16, text('reply'));
    t.raw.sendRaw(
      encodeHeader({ kind: 'open', channel: 1, exchange: 1, seq: 0, length: open.length })
    );
    t.raw.sendRaw(open.subarray(0, 2));
    await t.pair.settle();
    expect(t.sent.cancel()).toBe(true);
    t.raw.sendRaw(open.subarray(2));
    await t.pair.settle();
    expect(t.connection.counters()).toMatchObject({ droppedPages: 1, metadataBytes: 0 });
    expect(t.budget.counters().chargedBytes).toBe(0);
    // Pages of the dropped reply have no stream and are dropped too.
    t.raw.send({ kind: 'data', channel: 1, exchange: 1, seq: 1 }, bytes(4));
    t.raw.send({ kind: 'ack', channel: 1, exchange: 1, seq: 0 }, Uint8Array.of(2));
    await t.pair.settle();
    expect(await t.sent.settled).toMatchObject({ result: 'cancelled', replyPages: 0 });
    expect(t.connection.state).toBe('open');
    expect(t.connection.request({ channel: 'job', metadata: text('next') }).ok).toBe(true);
  });

  test('a partial reply page is dropped after a cancel', async () => {
    const t = await initiatorRig();
    t.raw.send({ kind: 'open', channel: 1, exchange: 1, seq: 0 }, openPayload(16, text('r')));
    await t.pair.settle();
    t.raw.sendRaw(encodeHeader({ kind: 'data', channel: 1, exchange: 1, seq: 1, length: 3 }));
    t.raw.sendRaw(bytes(1));
    await t.pair.settle();
    t.sent.cancel();
    t.raw.sendRaw(bytes(2));
    await t.pair.settle();
    expect(t.connection.counters()).toMatchObject({ droppedPages: 1, bufferedBytes: 0 });
    // Only the reply metadata (4 + 1 bytes) stays charged until the acknowledgement.
    expect(t.budget.counters().chargedBytes).toBe(5);
    t.raw.send({ kind: 'ack', channel: 1, exchange: 1, seq: 0 }, Uint8Array.of(2));
    await t.pair.settle();
    expect(t.budget.counters().chargedBytes).toBe(0);
    expect(await t.sent.settled).toMatchObject({ result: 'cancelled', replyPages: 0 });
  });
});

describe('outgoing sources after a stop', () => {
  test('a chunk that an async source yields after a cancel is neither sent nor kept', async () => {
    const t = rig();
    let release: () => void = () => undefined;
    const gate = new Promise<void>((resolve) => {
      release = resolve;
    });
    let finished = false;
    async function* source() {
      try {
        yield bytes(16, 1);
        await gate;
        yield bytes(16, 2);
      } finally {
        finished = true;
      }
    }
    const sent = t.initiator.request({
      channel: 'job',
      metadata: text('a'),
      body: { maxBytes: 32, chunks: source() },
    });
    if (!sent.ok) throw new Error(sent.reason);
    await t.pair.settle();
    const request = t.requests[0];
    request.signal.addEventListener('abort', () => request.acknowledgeCancel());
    const pagesBefore = t.initiator.counters().pagesSent;
    sent.value.cancel();
    release();
    await t.pair.settle();
    expect(finished).toBe(true);
    expect(t.initiator.counters().pagesSent).toBe(pagesBefore);
    expect(t.initiator.counters().unflushedBytes).toBe(0);
    expect((await sent.value.settled).result).toBe('cancelled');
    expect(t.budget.counters().chargedBytes).toBe(0);
  });
});

describe('the frame boundary', () => {
  test('an unexpected exception in frame processing closes the connection', async () => {
    let fail = false;
    const base = createManualClock();
    const clock: TransportClock = {
      now: () => {
        if (fail) {
          // One failure only: the close path reads the clock too.
          fail = false;
          throw new Error('synthetic');
        }
        return base.now();
      },
      schedule: (delay, run) => base.schedule(delay, run),
    };
    const r = await responderRig(clock);
    fail = true;
    r.raw.send({ kind: 'data', channel: 1, exchange: 1, seq: 1 }, bytes(4));
    await r.pair.settle();
    expect(await r.connection.closed).toMatchObject({ reason: 'internal-error' });
    expect(r.budget.counters()).toMatchObject({ reservedBytes: 0, chargedBytes: 0 });
  });
});
