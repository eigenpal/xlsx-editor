/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Exchanges, paging, consumer credit, priority and cancellation of the worker transport
// (server-workbook-calculation task 1.3, design section 6, "Transport"). Trusted synthetic
// inputs, a manual clock and an in-memory link only.
import { describe, expect, test } from 'bun:test';
import { createTransportConnection } from '../connection';
import { collectBody } from '../incoming';
import { bytes, drain, kinds, rig, text } from './harness';

describe('a complete exchange', () => {
  test('pages an upload and a reply within the credit window and releases everything', async () => {
    const t = rig();
    const upload = bytes(100, 3);
    const sent = t.initiator.request({
      channel: 'job',
      metadata: text('SECRET-7Q'),
      body: upload,
      ordinal: 41,
    });
    if (!sent.ok) throw new Error(sent.reason);
    await t.pair.settle();

    // The responder has not read. The open frame returned its credit at once, so the window of
    // two pages holds exactly two data pages.
    const request = t.requests[0];
    expect([...request.metadata]).toEqual([...text('SECRET-7Q')]);
    expect(t.responder.counters().bufferedBytes).toBe(32);
    expect(t.initiator.counters().pagesSent).toBe(2);

    const received = await drain(request.body, t.pair);
    expect(received.bytes).toEqual(upload);
    expect(received.pages).toBe(7);
    expect(t.responder.counters().peakBufferedBytes).toBeLessThanOrEqual(2 * 16);

    const reply = bytes(40, 9);
    expect(request.respond({ metadata: text('done'), body: reply })).toEqual({
      ok: true,
      value: undefined,
    });
    await t.pair.settle();
    const answer = await sent.value.reply;
    if (!answer.ok) throw new Error(answer.reason);
    expect([...answer.value.metadata]).toEqual([...text('done')]);
    expect((await drain(answer.value, t.pair)).bytes).toEqual(reply);
    await t.pair.settle();

    const outcome = await sent.value.settled;
    expect(outcome).toMatchObject({
      exchange: 1,
      ordinal: 41,
      side: 'initiator',
      channel: 'job',
      result: 'completed',
      reason: 'none',
      requestPages: 7,
      requestBytes: 100,
      replyPages: 3,
      replyBytes: 40,
      cancelAtMs: -1,
    });
    expect(await request.settled).toMatchObject({
      side: 'responder',
      result: 'completed',
      ordinal: 0,
    });
    for (const side of [t.initiator, t.responder]) {
      expect(side.openExchanges).toBe(0);
      expect(side.counters()).toMatchObject({
        bufferedBytes: 0,
        metadataBytes: 0,
        unflushedBytes: 0,
      });
    }
    expect(t.initiator.counters()).toMatchObject({
      payloadBytesSent: 100,
      payloadBytesReceived: 40,
      exchangesCompleted: 1,
    });
    // The live charge returns to zero. Only the two fixed reservations remain.
    expect(t.budget.counters().chargedBytes).toBe(0);
    expect(t.budget.counters().peakChargedBytes).toBeLessThanOrEqual(
      t.budget.counters().reservedBytes
    );
    // The outcome and the counters hold no metadata.
    expect(JSON.stringify([outcome, t.initiator.counters(), t.responder.counters()])).not.toContain(
      'SECRET'
    );
  });

  test('works when every byte arrives in its own chunk', async () => {
    const t = rig({ chunkBytes: 1 });
    const sent = t.initiator.request({ channel: 'edit', metadata: text('m'), body: bytes(50) });
    if (!sent.ok) throw new Error(sent.reason);
    await t.pair.settle();
    const request = t.requests[0];
    const pending = collectBody(request.body, 512);
    await t.pair.settle();
    expect(await pending).toEqual({ ok: true, bytes: bytes(50) });
    request.respond({ metadata: text('r') });
    await t.pair.settle();
    const answer = await sent.value.reply;
    if (!answer.ok) throw new Error(answer.reason);
    const end = answer.value.next();
    await t.pair.settle();
    expect(await end).toEqual({ kind: 'end' });
    await t.pair.settle();
    expect((await sent.value.settled).result).toBe('completed');
  });

  test('pulls an async source one chunk at a time and splits chunks into pages without copies', async () => {
    const t = rig();
    let pulled = 0;
    async function* source() {
      for (let index = 0; index < 4; index += 1) {
        pulled += 1;
        yield bytes(40, index);
      }
    }
    const sent = t.initiator.request({
      channel: 'job',
      metadata: text('s'),
      body: { maxBytes: 160, chunks: source() },
    });
    if (!sent.ok) throw new Error(sent.reason);
    await t.pair.settle();
    // Two credited pages fit in the first 40-byte chunk, so the source gave one chunk only.
    expect(pulled).toBe(1);
    const received = await drain(t.requests[0].body, t.pair);
    expect(received.bytes.length).toBe(160);
    expect(received.pages).toBe(12);
    expect(pulled).toBe(4);
  });
});

describe('priority and fairness', () => {
  test('an edit page leaves before queued job pages', async () => {
    const t = rig();
    const job = t.initiator.request({ channel: 'job', metadata: text('j'), body: bytes(64) });
    const edit = t.initiator.request({ channel: 'edit', metadata: text('e'), body: bytes(8) });
    if (!job.ok || !edit.ok) throw new Error('refused');
    await t.pair.settle();
    const opens = t.toResponder.filter((frame) => frame.kind === 'open');
    // The edit request takes the first exchange number although the job came first.
    expect(opens.map((frame) => [frame.channel, frame.exchange])).toEqual([
      [2, 1],
      [1, 2],
    ]);
  });
});

describe('cancellation', () => {
  test('a cancel frame overtakes blocked pages and the handler acknowledges it', async () => {
    const t = rig();
    const sent = t.initiator.request({ channel: 'job', metadata: text('c'), body: bytes(200) });
    if (!sent.ok) throw new Error(sent.reason);
    await t.pair.settle();
    const request = t.requests[0];
    let aborted = false;
    request.signal.addEventListener('abort', () => {
      aborted = true;
      request.acknowledgeCancel();
    });
    expect(t.initiator.counters().pagesSent).toBe(2);

    t.clock.advance(5);
    expect(sent.value.cancel()).toBe(true);
    expect(sent.value.cancel()).toBe(false);
    expect(await sent.value.reply).toEqual({ ok: false, reason: 'cancelled' });
    await t.pair.settle();
    expect(aborted).toBe(true);
    // The request stopped at the window: the cancel frame did not wait for credit.
    expect(t.toResponder.filter((frame) => frame.kind === 'data').length).toBe(2);
    expect(kinds(t.toResponder)).toContain('cancel');
    expect(await sent.value.settled).toMatchObject({
      result: 'cancelled',
      reason: 'cancelled',
      cancelAtMs: 5,
    });
    expect(await request.settled).toMatchObject({ result: 'cancelled' });
    expect(t.responder.counters()).toMatchObject({
      bufferedBytes: 0,
      cancelsReceived: 1,
      cancelAcksSent: 1,
    });
    expect(t.initiator.counters()).toMatchObject({ cancelsSent: 1, cancelAcksReceived: 1 });
    expect(t.initiator.state).toBe('open');
  });

  test('respond or refuse after a cancellation acknowledges it', async () => {
    const t = rig();
    const first = t.initiator.request({ channel: 'job', metadata: text('1') });
    const second = t.initiator.request({ channel: 'edit', metadata: text('2') });
    if (!first.ok || !second.ok) throw new Error('refused');
    await t.pair.settle();
    first.value.cancel();
    second.value.cancel();
    await t.pair.settle();
    const [edit, job] = t.requests;
    expect(job.respond({ metadata: text('late') })).toEqual({ ok: false, reason: 'cancelled' });
    expect(edit.refuse()).toBe(true);
    expect(edit.acknowledgeCancel()).toBe(false);
    await t.pair.settle();
    expect((await first.value.settled).result).toBe('cancelled');
    expect((await second.value.settled).result).toBe('cancelled');
    expect(t.responder.counters().cancelAcksSent).toBe(2);
  });

  test('a streaming reply stops its source and acknowledges without the handler', async () => {
    const t = rig();
    let returned = false;
    function* source() {
      try {
        for (let index = 0; index < 100; index += 1) yield bytes(16, index);
      } finally {
        returned = true;
      }
    }
    const sent = t.initiator.request({ channel: 'job', metadata: text('s') });
    if (!sent.ok) throw new Error(sent.reason);
    await t.pair.settle();
    t.requests[0].respond({ metadata: text('r'), body: { maxBytes: 1_600, chunks: source() } });
    await t.pair.settle();
    sent.value.cancel();
    await t.pair.settle();
    expect(returned).toBe(true);
    expect(await sent.value.settled).toMatchObject({ result: 'cancelled' });
    expect(t.budget.counters().chargedBytes).toBe(0);
  });

  test('a missing acknowledgement closes the connection after cancelAckMs', async () => {
    const t = rig();
    const sent = t.initiator.request({ channel: 'job', metadata: text('x') });
    if (!sent.ok) throw new Error(sent.reason);
    await t.pair.settle();
    sent.value.cancel();
    await t.pair.settle();
    t.clock.advance(249);
    expect(t.initiator.state).toBe('open');
    t.clock.advance(1);
    expect(t.initiator.state).toBe('closed');
    expect(await t.initiator.closed).toEqual({ reason: 'cancel-timeout', atMs: 250 });
    expect(await sent.value.settled).toMatchObject({
      result: 'closed',
      closeReason: 'cancel-timeout',
    });
  });

  test('a cancelled request that never reached the link ends locally', async () => {
    const t = rig();
    const sent = t.initiator.request({ channel: 'diagnostic', metadata: text('d') });
    if (!sent.ok) throw new Error(sent.reason);
    expect(sent.value.cancel()).toBe(true);
    expect(await sent.value.settled).toMatchObject({ exchange: 0, result: 'cancelled' });
    await t.pair.settle();
    expect(t.toResponder.some((frame) => frame.kind === 'open' || frame.kind === 'cancel')).toBe(
      false
    );
    // The next request still takes exchange number 1.
    const next = t.initiator.request({ channel: 'diagnostic', metadata: text('d') });
    if (!next.ok) throw new Error(next.reason);
    await t.pair.settle();
    expect(t.requests[0].exchange).toBe(1);
  });

  test('reply pages that cross a cancellation are dropped and their credit returns', async () => {
    const t = rig();
    const sent = t.initiator.request({ channel: 'job', metadata: text('r') });
    if (!sent.ok) throw new Error(sent.reason);
    await t.pair.settle();
    t.requests[0].respond({ metadata: text('big'), body: bytes(64) });
    t.pair.deliver();
    await Promise.resolve();
    await Promise.resolve();
    // Cancel while reply pages are still in the pipe.
    sent.value.cancel();
    await t.pair.settle();
    const outcome = await sent.value.settled;
    expect(outcome.result).toBe('cancelled');
    expect(t.initiator.counters().bufferedBytes).toBe(0);
    expect(t.budget.counters().chargedBytes).toBe(0);
    expect(t.responder.counters().cancelAcksSent).toBe(1);
  });
});

describe('blocked receivers', () => {
  test('a consumer that keeps a page loses its exchange and the credit returns', async () => {
    // With equal times, the sender's credit timer can fire first and disconnect instead.
    const t = rig({ initiatorTimeouts: { blockedReceiverMs: 5_000 } });
    const sent = t.initiator.request({ channel: 'job', metadata: text('b'), body: bytes(64) });
    if (!sent.ok) throw new Error(sent.reason);
    await t.pair.settle();
    t.clock.advance(999);
    expect(t.responder.openExchanges).toBe(1);
    t.clock.advance(1);
    await t.pair.settle();
    expect(await sent.value.reply).toEqual({ ok: false, reason: 'consumer-blocked' });
    expect(await sent.value.settled).toMatchObject({
      result: 'refused',
      reason: 'consumer-blocked',
    });
    expect(t.responder.counters()).toMatchObject({ consumerBlockedCancels: 1, bufferedBytes: 0 });
    expect(t.responder.state).toBe('open');
  });

  test('a peer that returns no credit is disconnected', async () => {
    // The responder waits longer than the initiator, so only the initiator timer can fire.
    const t = rig({ responderTimeouts: { blockedReceiverMs: 5_000 } });
    const sent = t.initiator.request({ channel: 'job', metadata: text('p'), body: bytes(64) });
    if (!sent.ok) throw new Error(sent.reason);
    await t.pair.settle();
    t.clock.advance(1_000);
    expect(await t.initiator.closed).toEqual({ reason: 'peer-blocked', atMs: 1_000 });
    await t.pair.settle();
    expect(t.responder.state).toBe('closed');
    expect(await t.responder.closed).toMatchObject({ reason: 'link-ended' });
    expect(t.budget.counters()).toMatchObject({ reservedBytes: 0, chargedBytes: 0 });
  });

  test('a peer that reads no bytes is disconnected', async () => {
    const t = rig({ pipeBytes: 32 });
    await t.pair.settle();
    t.pair.hold('b', true);
    t.initiator.request({ channel: 'edit', metadata: text('h'), body: bytes(16) });
    await t.pair.settle();
    expect(t.pair.queuedBytes('b')).toBeGreaterThan(0);
    t.clock.advance(1_000);
    expect(await t.initiator.closed).toMatchObject({ reason: 'peer-blocked' });
  });

  test('a peer that never sends hello is disconnected', async () => {
    const t = rig();
    t.pair.hold('a', true);
    await t.pair.settle();
    t.clock.advance(1_000);
    expect(await t.initiator.closed).toMatchObject({ reason: 'peer-blocked' });
  });

  test('a blocked diagnostic reader cannot hold the credit of an edit', async () => {
    const t = rig();
    const diagnostic = t.initiator.request({ channel: 'diagnostic', metadata: text('d') });
    if (!diagnostic.ok) throw new Error(diagnostic.reason);
    await t.pair.settle();
    t.requests[0].respond({ metadata: text('trace'), body: bytes(64) });
    await t.pair.settle();
    // The diagnostic reply is never read. An edit still completes in both directions.
    const edit = t.initiator.request({ channel: 'edit', metadata: text('e'), body: bytes(12) });
    if (!edit.ok) throw new Error(edit.reason);
    await t.pair.settle();
    const request = t.requests[1];
    const body = collectBody(request.body, 512);
    await t.pair.settle();
    expect((await body).ok).toBe(true);
    request.respond({ metadata: text('receipt') });
    await t.pair.settle();
    const answer = await edit.value.reply;
    if (!answer.ok) throw new Error(answer.reason);
    const end = answer.value.next();
    await t.pair.settle();
    expect(await end).toEqual({ kind: 'end' });
    await t.pair.settle();
    expect((await edit.value.settled).result).toBe('completed');
  });
});

describe('closing', () => {
  test('a local close ends every exchange and releases both reservations', async () => {
    const t = rig();
    const sent = t.initiator.request({ channel: 'job', metadata: text('q'), body: bytes(64) });
    if (!sent.ok) throw new Error(sent.reason);
    await t.pair.settle();
    t.initiator.close();
    await t.pair.settle();
    expect(await t.initiator.closed).toMatchObject({ reason: 'local-close' });
    expect(await t.responder.closed).toMatchObject({ reason: 'peer-close' });
    expect(await sent.value.settled).toMatchObject({
      result: 'closed',
      closeReason: 'local-close',
    });
    expect(await t.requests[0].settled).toMatchObject({
      result: 'closed',
      closeReason: 'peer-close',
    });
    expect(t.requests[0].signal.aborted).toBe(true);
    expect(t.budget.counters()).toMatchObject({ reservedBytes: 0, chargedBytes: 0, releases: 2 });
    expect(t.initiator.request({ channel: 'job', metadata: text('late') })).toEqual({
      ok: false,
      reason: 'not-open',
    });
  });

  test('an abrupt exit releases everything on both sides', async () => {
    const t = rig();
    t.initiator.request({ channel: 'job', metadata: text('q'), body: bytes(64) });
    await t.pair.settle();
    const read = t.requests[0].body.next();
    await t.pair.settle();
    const page = await read;
    if (page.kind !== 'page') throw new Error(page.kind);
    t.pair.sever();
    expect(await t.responder.closed).toMatchObject({ reason: 'link-ended' });
    expect(await t.initiator.closed).toMatchObject({ reason: 'link-ended' });
    // A page held across the exit loses its credit and charge. Its bytes stay readable, so a
    // consumer that already awaited it cannot fail on them, and its own release is a no-op.
    expect(page.page.release()).toBe(false);
    expect(page.page.bytes).toEqual(bytes(16));
    expect(t.budget.counters()).toMatchObject({ reservedBytes: 0, chargedBytes: 0 });
  });

  test('a connection that does not fit the budget is refused', () => {
    const t = rig();
    const reserved = t.budget.counters().reservedBytes;
    const small = rig({ budgetBytes: reserved });
    expect(
      createTransportConnection({
        role: 'initiator',
        link: small.pair.a,
        limits: small.limits,
        budget: small.budget,
        clock: small.clock,
        validateMetadata: () => true,
      })
    ).toEqual({ ok: false, reason: 'budget-exhausted' });
  });
});
