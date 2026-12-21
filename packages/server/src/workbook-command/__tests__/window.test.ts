/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { describe, expect, test } from 'bun:test';
import { commandLimits } from '../limits';
import { decodeRecord, decodeSnapshot, encodeRecord, encodeSnapshot } from '../record';
import type {
  CommandEnvelope,
  ContentDigest,
  EditReceipt,
  LogicalRevision,
  SessionGeneration,
} from '../types';
import { ReceiptWindow, type Preflight } from '../window';
import { digestOf, edit, envelope, GEN, history, nodeDigest, number, setValue } from './support';

function set(ref: string, n: number) {
  return [setValue(ref, number(n))];
}

/** Runs one command through the window as the worker would, with `changed` from the store. */
async function run(w: ReceiptWindow, env: CommandEnvelope, changed = true) {
  const pre = w.preflight(env, await digestOf(env));
  if (!pre.ok || pre.kind !== 'new') return { pre, record: null };
  const receipt = w.receiptFor(pre.ticket, changed);
  const out = encodeRecord(receipt, env);
  if (!out.ok) throw new Error('too large');
  w.commit(pre.ticket, receipt);
  return { pre, receipt, record: out.bytes };
}

function code(pre: Preflight) {
  return pre.ok ? pre.kind : pre.code;
}

describe('ReceiptWindow: order of the checks', () => {
  test('a new open is revision 1 with no request', () => {
    const w = ReceiptWindow.open(GEN);
    expect(w.revision).toBe(1 as LogicalRevision);
    expect(w.lastRequestId).toBe(0);
    expect(w.watermark).toBe(0);
    expect(w.snapshot()).toEqual({
      revision: 1 as LogicalRevision,
      lastRequestId: 0,
      receipts: [],
    });
  });

  test('accepted edits use consecutive ids and advance the revision', async () => {
    const w = ReceiptWindow.open(GEN);
    const a = await run(w, envelope(edit(1, 1, set('B2', 41))));
    const b = await run(w, envelope(edit(2, 2, set('B2', 50))));
    expect(a.receipt).toEqual({
      requestId: 1,
      kind: 'edit',
      baseRevision: 1,
      revision: 2,
      outcome: 'accepted',
      contentDigest: await digestOf(envelope(edit(1, 1, set('B2', 41)))),
    } as unknown as EditReceipt);
    expect(b.receipt!.revision).toBe(3 as LogicalRevision);
    expect(w.revision).toBe(3 as LogicalRevision);
    expect(w.lastRequestId).toBe(2);
  });

  test('a retry after a later edit returns its receipt before the base check', async () => {
    const w = ReceiptWindow.open(GEN);
    const x = envelope(edit(1, 1, set('B2', 41)));
    const first = await run(w, x);
    await run(w, envelope(edit(2, 2, set('B2', 50))));
    // The base revision of x is stale now, but the receipt check runs first.
    const again = w.preflight(x, await digestOf(x));
    expect(again).toEqual({ ok: true, kind: 'duplicate', receipt: first.receipt! });
    expect(w.revision).toBe(3 as LogicalRevision);
    expect(w.counters().receiptHits).toBe(1);
    expect(w.counters().tickets).toBe(2);
  });

  test('the same id with other content is request-reused, with the unchanged revision', async () => {
    const w = ReceiptWindow.open(GEN);
    await run(w, envelope(edit(1, 1, set('B2', 41))));
    const other = envelope(edit(1, 1, set('B2', 42)));
    expect(w.preflight(other, await digestOf(other))).toEqual({
      ok: false,
      code: 'request-reused',
      revision: 2 as LogicalRevision,
    });
    // The same content with another base revision is other content.
    const rebased = envelope(edit(1, 2, set('B2', 41)));
    expect(code(w.preflight(rebased, await digestOf(rebased)))).toBe('request-reused');
    // The type is part of the content.
    const typed = envelope(edit(1, 1, [setValue('B2', { type: 'string', value: '41' })]));
    expect(code(w.preflight(typed, await digestOf(typed)))).toBe('request-reused');
    expect(w.counters().receiptConflicts).toBe(3);
  });

  test('ids that left the window are expired; the window is exact', async () => {
    const limits = commandLimits({ receiptWindow: 3 })!;
    const w = ReceiptWindow.open(GEN, limits);
    const sent: CommandEnvelope[] = [];
    for (let id = 1; id <= 5; id += 1) {
      const env = envelope(edit(id, id, set('A1', id)));
      sent.push(env);
      await run(w, env);
    }
    expect(w.watermark).toBe(2);
    for (const env of sent.slice(0, 2))
      expect(w.preflight(env, await digestOf(env))).toEqual({
        ok: false,
        code: 'request-expired',
        revision: 6 as LogicalRevision,
      });
    for (const env of sent.slice(2))
      expect(code(w.preflight(env, await digestOf(env)))).toBe('duplicate');
    expect(w.counters().receiptExpired).toBe(2);
    expect(w.counters().expired).toBe(2);
    expect(w.snapshot().receipts.map((r) => r.requestId)).toEqual([3, 4, 5] as never);
  });

  test('a gap, a stale revision and a stale generation are refused and use no id', async () => {
    const w = ReceiptWindow.open(GEN);
    await run(w, envelope(edit(1, 1, set('A1', 1))));
    const gap = envelope(edit(3, 2, set('A1', 2)));
    expect(w.preflight(gap, await digestOf(gap))).toEqual({
      ok: false,
      code: 'request-gap',
      revision: 2 as LogicalRevision,
    });
    const stale = envelope(edit(2, 1, set('A1', 2)));
    expect(w.preflight(stale, await digestOf(stale))).toEqual({
      ok: false,
      code: 'stale-revision',
      revision: 2 as LogicalRevision,
    });
    const ahead = envelope(edit(2, 3, set('A1', 2)));
    expect(code(w.preflight(ahead, await digestOf(ahead)))).toBe('stale-revision');
    const other = envelope({ ...edit(1, 1, set('A1', 1)), generation: 'another' });
    expect(code(w.preflight(other, await digestOf(other)))).toBe('stale-generation');
    // A stale generation never gets a receipt, even for content that this window holds.
    expect(w.counters().receiptHits).toBe(0);
    // The corrected command takes id 2.
    const fixed = await run(w, envelope(edit(2, 2, set('A1', 2))));
    expect(fixed.receipt!.requestId).toBe(2 as never);
    expect(w.counters().refused).toMatchObject({
      'request-gap': 1,
      'stale-revision': 2,
      'stale-generation': 1,
    });
  });

  test('a released ticket leaves the id free for other content', async () => {
    const w = ReceiptWindow.open(GEN);
    const bad = envelope(edit(1, 1, [setValue('A1', { type: 'formula', text: 'SUM(' })]));
    const pre = w.preflight(bad, await digestOf(bad));
    if (!pre.ok || pre.kind !== 'new') throw new Error('expected new');
    w.release(pre.ticket);
    expect(w.lastRequestId).toBe(0);
    const good = envelope(edit(1, 1, set('A1', 1)));
    expect(code(w.preflight(good, await digestOf(good)))).toBe('new');
    expect(w.counters().released).toBe(1);
  });

  test('one ticket at a time', async () => {
    const w = ReceiptWindow.open(GEN);
    const a = envelope(edit(1, 1, set('A1', 1)));
    const pre = w.preflight(a, await digestOf(a));
    expect(code(pre)).toBe('new');
    expect(w.preflight(a, await digestOf(a))).toEqual({
      ok: false,
      code: 'busy',
      revision: 1 as LogicalRevision,
    });
    if (!pre.ok || pre.kind !== 'new') throw new Error('expected new');
    w.commit(pre.ticket, w.receiptFor(pre.ticket, true));
    expect(code(w.preflight(a, await digestOf(a)))).toBe('duplicate');
  });

  test('tickets and receipts are checked by identity', async () => {
    const w = ReceiptWindow.open(GEN);
    const a = envelope(edit(1, 1, set('A1', 1)));
    const pre = w.preflight(a, await digestOf(a));
    if (!pre.ok || pre.kind !== 'new') throw new Error('expected new');
    const copy = { ...pre.ticket };
    expect(() => w.receiptFor(copy, true)).toThrow(RangeError);
    expect(() => w.release(copy)).toThrow(RangeError);
    // No receipt asked yet.
    expect(() =>
      w.commit(pre.ticket, {
        ...(pre.ticket as object),
        revision: 2,
        outcome: 'accepted',
      } as unknown as EditReceipt)
    ).toThrow(RangeError);
    const receipt = w.receiptFor(pre.ticket, true);
    expect(() => w.commit(pre.ticket, { ...receipt })).toThrow(RangeError);
    w.commit(pre.ticket, receipt);
    expect(() => w.commit(pre.ticket, receipt)).toThrow(RangeError);
    expect(() => w.release(pre.ticket)).toThrow(RangeError);
    expect(w.lastRequestId).toBe(1);
  });

  test('a no-op is journaled, keeps the revision, and its retry returns the no-op receipt', async () => {
    const w = ReceiptWindow.open(GEN);
    await run(w, envelope(edit(1, 1, set('B2', 41))));
    const same = envelope(edit(2, 2, set('B2', 41)));
    const noop = await run(w, same, false);
    expect(noop.receipt).toMatchObject({
      requestId: 2,
      baseRevision: 2,
      revision: 2,
      outcome: 'no-op',
    });
    expect(noop.record).not.toBeNull();
    expect(w.revision).toBe(2 as LogicalRevision);
    expect(w.lastRequestId).toBe(2);
    await run(w, envelope(edit(3, 2, set('B2', 50))));
    expect(w.preflight(same, await digestOf(same))).toEqual({
      ok: true,
      kind: 'duplicate',
      receipt: noop.receipt!,
    });
    expect(w.counters().noOps).toBe(1);
  });

  test('undo and redo are commands with their own ids', async () => {
    const w = ReceiptWindow.open(GEN);
    await run(w, envelope(edit(1, 1, set('A1', 1))));
    const undo = await run(w, envelope(history('undo', 2, 2)));
    const redo = await run(w, envelope(history('redo', 3, 3)));
    expect(undo.receipt).toMatchObject({ kind: 'undo', baseRevision: 2, revision: 3 });
    expect(redo.receipt).toMatchObject({ kind: 'redo', baseRevision: 3, revision: 4 });
    const again = envelope(history('undo', 2, 2));
    expect(code(w.preflight(again, await digestOf(again)))).toBe('duplicate');
    const swapped = envelope(history('redo', 2, 2));
    expect(code(w.preflight(swapped, await digestOf(swapped)))).toBe('request-reused');
  });

  test('a closed window refuses everything', async () => {
    const w = ReceiptWindow.open(GEN);
    const a = envelope(edit(1, 1, set('A1', 1)));
    const pre = w.preflight(a, await digestOf(a));
    if (!pre.ok || pre.kind !== 'new') throw new Error('expected new');
    const receipt = w.receiptFor(pre.ticket, true);
    w.close();
    expect(w.closed).toBe(true);
    expect(() => w.commit(pre.ticket, receipt)).toThrow(RangeError);
    expect(() => w.receiptFor(pre.ticket, true)).toThrow(RangeError);
    expect(() => w.release(pre.ticket)).toThrow(RangeError);
    expect(w.preflight(a, await digestOf(a))).toEqual({
      ok: false,
      code: 'closed',
      revision: 1 as LogicalRevision,
    });
    const rec = encodeRecord(receipt, a);
    if (!rec.ok) throw new Error('too large');
    const decoded = await decodeRecord(rec.bytes, nodeDigest);
    if (!decoded.ok) throw new Error(decoded.fault);
    expect(w.replay(decoded.record)).toEqual({ ok: false, fault: 'closed' });
    expect(w.lastRequestId).toBe(0);
  });
});

describe('ReceiptWindow: restore and replay', () => {
  /** Runs `n` commands and keeps every record and the snapshot after `at` records. */
  async function journal(n: number, at: number, window = 1024) {
    const limits = commandLimits({ receiptWindow: window })!;
    const w = ReceiptWindow.open(GEN, limits);
    const records: Uint8Array[] = [];
    const sent: CommandEnvelope[] = [];
    let snapshot = encodeSnapshot(w.snapshot());
    for (let id = 1; id <= n; id += 1) {
      const env =
        id % 4 === 0
          ? envelope(history('undo', id, w.revision))
          : envelope(edit(id, w.revision, set('A1', id % 3)));
      sent.push(env);
      const out = await run(w, env, id % 5 !== 0);
      records.push(out.record!);
      if (id === at) snapshot = encodeSnapshot(w.snapshot());
    }
    return { w, limits, records, sent, snapshot };
  }

  async function rebuild(
    gen: SessionGeneration,
    snapshot: Uint8Array,
    records: readonly Uint8Array[],
    limits = commandLimits()!
  ) {
    const snap = decodeSnapshot(snapshot, limits);
    if (!snap.ok) throw new Error(snap.fault);
    const restored = ReceiptWindow.restore(gen, snap.snapshot, limits);
    if (!restored.ok) throw new Error(restored.fault);
    for (const bytes of records) {
      const rec = await decodeRecord(bytes, nodeDigest, limits);
      if (!rec.ok) throw new Error(rec.fault);
      const done = restored.window.replay(rec.record);
      if (!done.ok) throw new Error(done.fault);
    }
    return restored.window;
  }

  test('snapshot plus replay rebuilds the same window', async () => {
    const { w, limits, records, sent, snapshot } = await journal(12, 7, 6);
    const back = await rebuild(GEN, snapshot, records.slice(7), limits);
    expect(back.revision).toBe(w.revision);
    expect(back.lastRequestId).toBe(12);
    expect(back.watermark).toBe(w.watermark);
    expect(encodeSnapshot(back.snapshot())).toEqual(encodeSnapshot(w.snapshot()));
    expect(back.counters().replayed).toBe(5);
    // Retries after recovery: inside the window a duplicate, below it expired.
    for (const env of sent) {
      const out = back.preflight(env, await digestOf(env));
      expect(code(out)).toBe(env.requestId > 6 ? 'duplicate' : 'request-expired');
    }
  });

  test('a replay from the open snapshot rebuilds every receipt', async () => {
    const { w, records, snapshot } = await journal(9, 0);
    const back = await rebuild(GEN, snapshot, records);
    expect(encodeSnapshot(back.snapshot())).toEqual(encodeSnapshot(w.snapshot()));
  });

  test('a lost reply after a durable record: the retry after recovery is a duplicate', async () => {
    const { w, records, snapshot } = await journal(3, 3);
    const lost = envelope(edit(4, w.revision, set('C3', 7)));
    const pre = w.preflight(lost, await digestOf(lost));
    if (!pre.ok || pre.kind !== 'new') throw new Error('expected new');
    const receipt = w.receiptFor(pre.ticket, true);
    const rec = encodeRecord(receipt, lost);
    if (!rec.ok) throw new Error('too large');
    // The journal answered unknown, but the frame became durable.
    w.close();
    const back = await rebuild(GEN, snapshot, [rec.bytes]);
    expect(back.preflight(lost, await digestOf(lost))).toEqual({
      ok: true,
      kind: 'duplicate',
      receipt,
    });
    void records;
  });

  test('an unknown outcome that did not become durable: the retry applies once', async () => {
    const { w, snapshot } = await journal(3, 3);
    const lost = envelope(edit(4, w.revision, set('C3', 7)));
    w.close();
    const back = await rebuild(GEN, snapshot, []);
    const pre = back.preflight(lost, await digestOf(lost));
    expect(code(pre)).toBe('new');
    expect(back.revision).toBe(w.revision);
  });

  test('records out of order or on another base are faults', async () => {
    const { records, snapshot } = await journal(4, 0);
    const snap = decodeSnapshot(snapshot);
    if (!snap.ok) throw new Error(snap.fault);
    const decoded = [];
    for (const bytes of records) {
      const rec = await decodeRecord(bytes, nodeDigest);
      if (!rec.ok) throw new Error(rec.fault);
      decoded.push(rec.record);
    }
    const fresh = () => {
      const r = ReceiptWindow.restore(GEN, snap.snapshot);
      if (!r.ok) throw new Error(r.fault);
      return r.window;
    };
    expect(fresh().replay(decoded[1]!)).toEqual({ ok: false, fault: 'sequence' });
    const w = fresh();
    expect(w.replay(decoded[0]!)).toEqual({ ok: true });
    expect(w.replay(decoded[0]!)).toEqual({ ok: false, fault: 'sequence' });
    const moved = {
      ...decoded[1]!,
      receipt: { ...decoded[1]!.receipt, baseRevision: 9, revision: 10 },
    } as never;
    expect(w.replay(moved)).toEqual({ ok: false, fault: 'sequence' });
    const bent = { ...decoded[1]!, receipt: { ...decoded[1]!.receipt, revision: 7 } } as never;
    expect(w.replay(bent)).toEqual({ ok: false, fault: 'inconsistent' });
    expect(w.lastRequestId).toBe(1);
    // The right base revision with another request id is a fault too.
    const skipped = { ...decoded[1]!, receipt: { ...decoded[1]!.receipt, requestId: 3 } } as never;
    expect(w.replay(skipped)).toEqual({ ok: false, fault: 'sequence' });
    expect(w.lastRequestId).toBe(1);
    // A replay while a ticket is in flight is a fault.
    const env = envelope(edit(2, w.revision, set('Z9', 1)));
    const pre = w.preflight(env, await digestOf(env));
    expect(code(pre)).toBe('new');
    expect(w.replay(decoded[1]!)).toEqual({ ok: false, fault: 'sequence' });
  });

  test('restore checks the snapshot it gets', async () => {
    const { w } = await journal(5, 5);
    const snap = w.snapshot();
    expect(ReceiptWindow.restore(GEN, snap, commandLimits({ receiptWindow: 4 })!)).toEqual({
      ok: false,
      fault: 'too-large',
    });
    const broken = { ...snap, revision: (snap.revision + 1) as LogicalRevision };
    expect(ReceiptWindow.restore(GEN, broken)).toEqual({ ok: false, fault: 'sequence' });
    const gap = { ...snap, receipts: [snap.receipts[0]!, ...snap.receipts.slice(2)] };
    expect(ReceiptWindow.restore(GEN, gap)).toEqual({ ok: false, fault: 'sequence' });
    const ok = ReceiptWindow.restore(GEN, snap);
    expect(ok.ok && ok.window.lastRequestId).toBe(5);
    const empty = ReceiptWindow.restore(GEN, {
      revision: 4 as LogicalRevision,
      lastRequestId: 9,
      receipts: [],
    });
    if (!empty.ok) throw new Error(empty.fault);
    expect(empty.window.watermark).toBe(9);
    expect(empty.window.revision).toBe(4 as LogicalRevision);
    const late = envelope(edit(9, 4, set('A1', 1)));
    expect(code(empty.window.preflight(late, await digestOf(late)))).toBe('request-expired');
    const next = envelope(edit(10, 4, set('A1', 1)));
    expect(code(empty.window.preflight(next, await digestOf(next)))).toBe('new');
  });

  test('a restored window of another generation refuses the old commands', async () => {
    const { snapshot, sent } = await journal(3, 3);
    const back = await rebuild('other-open' as SessionGeneration, snapshot, []);
    expect(code(back.preflight(sent[0]!, await digestOf(sent[0]!)))).toBe('stale-generation');
  });
});

test('counters hold numbers only', async () => {
  const w = ReceiptWindow.open(GEN);
  await run(w, envelope(edit(1, 1, set('A1', 1))));
  const c = w.counters();
  expect(Object.isFrozen(c)).toBe(true);
  for (const value of Object.values(c)) {
    if (typeof value === 'object')
      for (const n of Object.values(value)) expect(typeof n).toBe('number');
    else expect(typeof value).toBe('number');
  }
  expect(c).toMatchObject({ preflights: 1, tickets: 1, committed: 1 });
  const digest: ContentDigest = 'f'.repeat(64) as ContentDigest;
  expect(code(w.preflight(envelope(edit(1, 1, set('A1', 1))), digest))).toBe('request-reused');
});
