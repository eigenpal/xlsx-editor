/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The host bridge of one bound session against a trusted model of the supervised facade:
// commands, the receipt window, uncertain writes, refusals, denial and the channel.
import { describe, expect, test } from 'bun:test';
import { createConnectionBridge } from '../bridge';
import { bridgeLimits } from '../ports';
import { DIGEST, GEN, HANDLE, TOKEN, edit, hello, setup, view } from './harness';

const receipt = (requestId: number, baseRevision: number) => ({
  requestId,
  baseRevision,
  revision: baseRevision + 1,
  outcome: 'accepted' as const,
  contentDigest: DIGEST,
});

describe('the bound session', () => {
  test('a hello opens the bound generation with stored values and no work', async () => {
    const h = setup();
    await h.send({ kind: 'hello', generation: null, lastRequestId: 0 });
    expect(h.sent).toEqual([
      {
        kind: 'opened',
        generation: GEN,
        revision: 1,
        lastRequestId: 0,
        oldestRequestId: 0,
        receipts: [],
        calculation: 'stored',
      },
    ]);
    // An open reads nothing, writes nothing and calculates nothing.
    expect([h.access.reads.length, h.access.writes.length, h.calls.calculate]).toEqual([0, 0, 0]);
  });

  test('a command becomes the exact writer bytes, and its receipt reaches the client', async () => {
    const h = setup();
    await h.send(edit(1, 1));
    expect(JSON.parse(new TextDecoder().decode(h.access.writes[0]))).toEqual({
      protocol: 1,
      generation: GEN,
      requestId: 1,
      baseRevision: 1,
      kind: 'edit',
      ops: [{ op: 'setCellValue', sheet: 'Items', ref: 'B2', value: { type: 'number', value: 4 } }],
    });
    expect(h.access.tokens).toEqual([TOKEN]);
    expect(h.sent).toEqual([
      {
        kind: 'receipt',
        generation: GEN,
        receipt: receipt(1, 1),
        duplicate: false,
        invalidation: { scope: 'workbook' },
      },
    ]);
    // A retry of the same request is the writer's duplicate: applied once.
    h.clear();
    await h.send(edit(1, 1));
    expect(h.sent).toMatchObject([{ kind: 'receipt', duplicate: true, receipt: receipt(1, 1) }]);
    expect(h.access.revision).toBe(2);
    expect(h.access.writes[1]).toEqual(h.access.writes[0]!);
    // The receipt window reaches the next opened.
    h.clear();
    await h.send(edit(2, 2, 6));
    await h.send(hello(2));
    expect(h.of('opened')).toEqual([
      {
        kind: 'opened',
        generation: GEN,
        revision: 3,
        lastRequestId: 2,
        oldestRequestId: 1,
        receipts: [receipt(1, 1), receipt(2, 2)],
        calculation: 'stale',
      },
    ]);
  });

  test('the receipt window is bounded and stays contiguous', async () => {
    const h = setup({ limits: { receiptWindow: 2 } });
    for (let i = 1; i <= 3; i += 1) await h.send(edit(i, i, 10 + i));
    await h.send(hello(3));
    const opened = h.of('opened')[0]!;
    expect(opened.receipts.map((r) => r.requestId)).toEqual([2, 3]);
    expect(opened).toMatchObject({ lastRequestId: 3, oldestRequestId: 2, revision: 4 });
  });

  test('writer refusals are typed, with the unchanged revision, and nothing applies', async () => {
    const h = setup();
    await h.send(edit(1, 5));
    await h.send(edit(3, 1));
    await h.send({ ...edit(1, 1), generation: 'f'.repeat(32) });
    expect(h.of('refused')).toEqual([
      { kind: 'refused', generation: GEN, requestId: 1, code: 'stale-revision', revision: 1 },
      { kind: 'refused', generation: GEN, requestId: 3, code: 'request-gap', revision: 1 },
      { kind: 'refused', generation: GEN, requestId: 1, code: 'stale-generation', revision: 1 },
    ]);
    // The other generation never reached the writer.
    expect(h.access.writes.length).toBe(2);
    expect(h.access.revision).toBe(1);
  });

  test('facade failures are definite refusals; a lost grant is a denial and the end', async () => {
    const h = setup();
    h.access.writeScript = [
      { ok: false, failure: 'busy' },
      { ok: false, failure: 'operation-not-granted' },
      { ok: false, failure: 'session-closed' },
    ];
    await h.send(edit(1, 1));
    await h.send(edit(1, 1));
    await h.send(edit(1, 1));
    expect(h.of('refused').map((m) => m.code)).toEqual(['busy', 'forbidden', 'closed']);
    h.access.writeScript = [{ ok: false, failure: 'revoked' }];
    await h.send(edit(1, 1));
    expect(h.sent.at(-1)).toEqual({ kind: 'denied', code: 'revoked' });
    const count = h.sent.length;
    await h.send(hello());
    await h.send(edit(1, 1));
    expect(h.sent.length).toBe(count);
    expect(h.bridge.counters().denied).toBe(1);
  });

  test('no grant at use time: denied, and nothing reaches the facade', async () => {
    const h = setup();
    h.grant = null;
    await h.send(edit(1, 1));
    expect(h.sent).toEqual([{ kind: 'denied', code: 'unauthorized' }]);
    expect(h.access.writes.length).toBe(0);
  });

  test('an uncertain write gets no reply; a hello settles it from the receipt window', async () => {
    const h = setup();
    h.access.writeScript = ['uncertain-commit'];
    await h.send(edit(1, 1));
    expect(h.sent).toEqual([]);
    expect(h.bridge.counters().uncertain).toBe(1);
    // The hello retries the exact bytes once: the writer answers the committed one as a duplicate.
    await h.send(hello(0));
    expect(h.access.writes.length).toBe(2);
    expect(h.access.writes[1]).toEqual(h.access.writes[0]!);
    expect(h.sent).toEqual([
      {
        kind: 'opened',
        generation: GEN,
        revision: 2,
        lastRequestId: 1,
        oldestRequestId: 1,
        receipts: [receipt(1, 1)],
        calculation: 'stale',
      },
    ]);
    expect(h.access.revision).toBe(2);
  });

  test('a write that stays uncertain stays unrecorded; the client retry settles it', async () => {
    const h = setup();
    h.access.writeScript = ['uncertain', 'uncertain'];
    await h.send(edit(1, 1));
    await h.send(hello(0));
    expect(h.of('opened')).toMatchObject([{ revision: 1, lastRequestId: 0, receipts: [] }]);
    await h.send(edit(1, 1));
    expect(h.of('receipt')).toMatchObject([{ duplicate: false, receipt: receipt(1, 1) }]);
    expect(h.access.writes.map((w) => new TextDecoder().decode(w))).toEqual(
      Array(3).fill(new TextDecoder().decode(h.access.writes[0]))
    );
  });

  test('a writer answer for another request stops the session', async () => {
    const h = setup();
    h.access.write = async () => ({
      ok: true,
      value: { revision: 2, answer: { kind: 'committed', receipt: receipt(7, 1) } },
    });
    await h.send(edit(1, 1));
    expect(h.sent).toEqual([]);
    expect(h.bridge.counters().answerFaults).toBe(1);
    h.access.write = async () => {
      throw new Error('never called');
    };
    await h.send(edit(1, 1));
    expect(h.of('refused')).toMatchObject([{ requestId: 1, code: 'closed' }]);
  });

  test('bad messages are dropped whole; a command with a valid envelope is refused', async () => {
    const h = setup();
    await h.send(null);
    await h.send({ kind: 'hello', generation: 'bad gen', lastRequestId: 0 });
    await h.send(
      Object.defineProperty({ kind: 'hello', generation: GEN }, 'lastRequestId', {
        get: () => 0,
        enumerable: true,
      })
    );
    await h.send(
      Object.assign(Object.create({ lastRequestId: 0 }), { kind: 'hello', generation: GEN })
    );
    expect(h.sent).toEqual([]);
    await h.send({ ...edit(4, 1), command: { kind: 'edit', ops: [{ op: 'insertRows' }] } });
    const many = { ...edit(5, 1) };
    many.command = { ...many.command, ops: Array(1025).fill(many.command.ops[0]) };
    await h.send(many);
    expect(h.of('refused')).toEqual([
      { kind: 'refused', generation: GEN, requestId: 4, code: 'malformed', revision: 1 },
      { kind: 'refused', generation: GEN, requestId: 5, code: 'too-large', revision: 1 },
    ]);
    expect(h.access.writes.length).toBe(0);
    expect(h.bridge.counters().badMessages).toBe(6);
  });

  test('a lost channel drops the replies to earlier messages; the next hello resumes', async () => {
    const h = setup();
    h.bridge.receive(edit(1, 1));
    h.bridge.channelDown();
    await h.bridge.settled();
    // The write still ran: its receipt reaches the next opened.
    expect(h.sent).toEqual([]);
    expect(h.access.revision).toBe(2);
    h.bridge.channelUp();
    await h.send(hello(0));
    expect(h.of('opened')).toMatchObject([{ revision: 2, lastRequestId: 1 }]);
  });

  test('a flood past the queue drops the channel', async () => {
    const h = setup({ limits: { maxQueue: 4 } });
    for (let i = 0; i < 6; i += 1) h.bridge.receive(hello());
    await h.bridge.settled();
    expect(h.calls.disconnect).toBe(1);
    expect(h.bridge.counters().floods).toBe(1);
  });

  test('limits only go down; the session must be valid', () => {
    expect(() => bridgeLimits({ pageBytes: 512 * 1024 })).toThrow(RangeError);
    expect(() => bridgeLimits({ maxQueue: 0 })).toThrow(RangeError);
    expect(() => bridgeLimits({ unknown: 1 } as never)).toThrow(RangeError);
    expect(bridgeLimits({ maxQueue: 8 }).maxQueue).toBe(8);
    const base = {
      access: setup().access,
      grant: () => TOKEN,
      sheetOrdinal: () => 0,
      send: () => {},
      scheduler: { setTimeout: () => 0, clearTimeout: () => {} },
    };
    expect(() =>
      createConnectionBridge({ ...base, session: { handle: HANDLE, revision: 0 } })
    ).toThrow(TypeError);
    expect(() =>
      createConnectionBridge({
        ...base,
        session: { handle: HANDLE, revision: 1, lastRequestId: -1 },
      })
    ).toThrow(TypeError);
  });

  test('after dispose nothing is sent and nothing reaches the facade', async () => {
    const h = setup();
    h.bridge.dispose();
    await h.send(hello());
    await h.send(edit(1, 1));
    await h.send(view(1, 1));
    expect([h.sent.length, h.access.writes.length, h.access.reads.length]).toEqual([0, 0, 0]);
  });
});
