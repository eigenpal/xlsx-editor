/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The worker command processor (server task 2.3): prepare, confirm, abandon, replay, snapshots,
// refusals, teardown and the order of released changes. Synthetic workbooks from the fixture
// builder and one committed synthetic fixture. In process, no transport and no journal.
import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import type {
  CommitResult,
  Prepared,
  PrepareResult,
  ReplayResult,
  WriterChange,
  WriterInput,
  WriterRefusalCode,
} from '../../workbook-writer/types';
import { openWriter, type WorkbookWriter } from '../../workbook-writer/writer';
import { commandLimits } from '../limits';
import { decodeRecord, decodeSnapshot, encodeSnapshot } from '../record';
import type { DigestPort, EditReceipt } from '../types';
import { commandProcessor, type CommandProcessor, type PrepareOutcome } from '../worker';
import { bytes, edit, GEN, history, nodeDigest, number, oneCell, setValue } from './support';

const SHEET = 'Sheet1';
const book = (): Uint8Array =>
  buildXlsx({ sheets: [{ name: SHEET, rows: row(1, [c('A1', 1), c('B1', 2, { f: 'A1+1' })]) }] });

function writerOf(data = book(), revision = 1): WorkbookWriter {
  const r = openWriter(data, revision);
  if (!r.ok) throw new Error(r.refusal);
  return r.writer;
}

function processorOf(w = writerOf(), options = {}): CommandProcessor {
  const p = commandProcessor(w, GEN, { digest: nodeDigest, ...options });
  if (p === null) throw new Error('no processor');
  return p;
}

const set = (id: number, base: number, ref: string, n: number, extra = {}) =>
  bytes(edit(id, base, [setValue(ref, number(n))], extra));

function expectPrepared(out: PrepareOutcome) {
  if (out.kind !== 'prepared') throw new Error(`expected prepared, got ${JSON.stringify(out)}`);
  return out;
}

/** A journal in memory: each durable record with its numbers. */
interface Entry {
  readonly record: Uint8Array;
  readonly sequence: number;
  readonly requestId: number;
  readonly revision: number;
}

async function commit(p: CommandProcessor, input: Uint8Array, journal: Entry[]) {
  const out = expectPrepared(await p.prepare(input));
  const sequence = (journal.at(-1)?.sequence ?? 0) + 1;
  journal.push({
    record: out.record,
    sequence,
    requestId: out.receipt.requestId,
    revision: out.receipt.revision,
  });
  expect(p.confirm(sequence)).toBe(true);
  return out;
}

describe('commandProcessor: construction', () => {
  test('the last representable revision permits retries but refuses another edit before preparation', async () => {
    const max = 0xffff_ffff;
    const w = writerOf(book(), max - 1);
    const p = processorOf(w, {
      snapshot: bytes({ snapshot: 1, revision: max - 1, lastRequestId: max - 2, receipts: [] }),
    });
    try {
      const last = set(max - 1, max - 1, 'A1', 42);
      const accepted = expectPrepared(await p.prepare(last));
      expect(Number(accepted.receipt.revision)).toBe(max);
      expect(p.confirm(max)).toBe(true);
      for (let i = 0; i < 2; i++) {
        expect(await p.prepare(set(max, max, 'A1', 9))).toMatchObject({
          kind: 'refused',
          code: 'revision-limit',
          revision: max,
        });
        expect(await p.prepare(last)).toMatchObject({
          kind: 'duplicate',
          receipt: accepted.receipt,
        });
        expect(w.state).toBe('ready');
        expect(Number(w.view()?.revision)).toBe(max);
      }
    } finally {
      p.close();
    }
  });

  test('refuses a bad generation, bad limits or a writer that is not ready', () => {
    const w = writerOf();
    for (const g of ['', GEN.toUpperCase(), GEN.slice(1), `${GEN.slice(1)}g`, `${GEN}0`, 7])
      expect(commandProcessor(w, g as string)).toBeNull();
    expect(
      commandProcessor(w, GEN, { limits: { ...commandLimits()!, receiptWindow: 0 } })
    ).toBeNull();
    expect(
      commandProcessor(w, GEN, { limits: commandLimits({ maxRecordBytes: 384 * 1024 })! })
    ).not.toBeNull();
    const pending = writerOf();
    const ticket = pending.prepare({ kind: 'undo', baseRevision: 1 });
    expect(ticket.ok).toBe(false);
    const busy = writerOf();
    const p = busy.prepare({
      kind: 'edit',
      baseRevision: 1,
      ops: [{ op: 'setCellValue', sheet: SHEET, ref: 'A1', value: { type: 'number', value: 9 } }],
      selectionBefore: null,
      selectionAfter: null,
    });
    expect(p.ok).toBe(true);
    expect(commandProcessor(busy, GEN)).toBeNull();
    const gone = writerOf();
    gone.dispose();
    expect(commandProcessor(gone, GEN)).toBeNull();
  });

  test('the window and the writer must start at the same revision', async () => {
    // A writer at a checkpoint revision needs the receipt snapshot of that checkpoint.
    const source = processorOf();
    const journal: Entry[] = [];
    await commit(source, set(1, 1, 'A1', 5), journal);
    await commit(source, set(2, 2, 'A1', 6), journal);
    const snap = source.snapshot()!;
    const image = writerOf().checkpoint()!.bytes;
    expect(commandProcessor(writerOf(image, 3), GEN)).toBeNull();
    expect(commandProcessor(writerOf(image, 3), GEN, { snapshot: snap })).not.toBeNull();
    expect(commandProcessor(writerOf(image, 2), GEN, { snapshot: snap })).toBeNull();
    expect(commandProcessor(writerOf(), GEN, { snapshot: snap })).toBeNull();
    expect(commandProcessor(writerOf(image, 3), GEN, { snapshot: bytes('{}') })).toBeNull();
    const padded = new Uint8Array([...snap, 0x20]);
    expect(commandProcessor(writerOf(image, 3), GEN, { snapshot: padded })).toBeNull();
  });
});

describe('prepare and confirm', () => {
  test('a prepared edit releases its change only after confirm', async () => {
    const w = writerOf();
    const seen: WriterChange[] = [];
    w.subscribe((change) => seen.push(change));
    const p = processorOf(w);
    const sel = oneCell(0, 0, SHEET);
    const out = expectPrepared(await p.prepare(set(1, 1, 'A1', 41, { selectionAfter: sel })));
    expect(out.receipt).toMatchObject({
      requestId: 1,
      kind: 'edit',
      baseRevision: 1,
      revision: 2,
      outcome: 'accepted',
    });
    expect(out.change as unknown).toEqual({
      changed: {
        parts: expect.any(Number),
        cells: 1,
        rows: 0,
        effects: expect.any(Number),
        wholeWorkbook: false,
      },
      history: 'added',
      stepRefused: null,
      selection: sel,
    });
    // The change summary is plain data.
    expect(JSON.parse(JSON.stringify(out.change))).toEqual(out.change);
    // The record is the canonical record of this receipt.
    const rec = await decodeRecord(out.record, nodeDigest);
    expect(rec.ok && rec.record.receipt).toEqual(out.receipt);
    expect(p.state).toBe('pending');
    expect(p.status()).toEqual({
      state: 'pending',
      revision: 1,
      lastRequestId: 0,
      lastSequence: 0,
      retainedSince: null,
      pending: { requestId: 1, baseRevision: 1, revision: 2, outcome: 'accepted' },
    });
    expect(seen).toEqual([]);
    expect(p.snapshot()).toBeNull();
    expect(p.confirm(7)).toBe(true);
    expect(seen.map((s) => [s.fromRevision, s.toRevision, s.sequence, s.replayed])).toEqual([
      [1, 2, 7, false],
    ]);
    expect(p.status()).toMatchObject({
      state: 'ready',
      revision: 2,
      lastRequestId: 1,
      lastSequence: 7,
      retainedSince: 7,
      pending: null,
    });
    expect(w.revision).toBe(2 as never);
  });

  test('a retry after a later edit returns the stored receipt and applies nothing', async () => {
    const w = writerOf();
    const p = processorOf(w);
    const journal: Entry[] = [];
    const first = await commit(p, set(1, 1, 'A1', 41), journal);
    await commit(p, set(2, 2, 'A1', 50), journal);
    const before = w.counters().prepared;
    for (let i = 0; i < 2; i += 1)
      expect(await p.prepare(set(1, 1, 'A1', 41))).toEqual({
        kind: 'duplicate',
        receipt: first.receipt,
      });
    expect(w.counters().prepared).toBe(before);
    expect(p.revision).toBe(3);
    expect(p.counters()).toMatchObject({ duplicates: 2, prepared: 2, confirmed: 2 });
    expect(p.counters().window.receiptHits).toBe(2);
  });

  test('a no-op keeps the revision, is journaled, and its retry is the no-op receipt', async () => {
    const p = processorOf();
    const journal: Entry[] = [];
    await commit(p, set(1, 1, 'A1', 41), journal);
    const same = await commit(p, set(2, 2, 'A1', 41), journal);
    expect(same.receipt).toMatchObject({
      requestId: 2,
      baseRevision: 2,
      revision: 2,
      outcome: 'no-op',
    });
    expect(same.change.history).toBe('unchanged');
    expect(p.revision).toBe(2);
    expect(await p.prepare(set(2, 2, 'A1', 41))).toEqual({
      kind: 'duplicate',
      receipt: same.receipt,
    });
    expect(expectPrepared(await p.prepare(set(3, 2, 'A1', 42))).receipt.revision).toBe(3 as never);
  });

  test('undo and redo are commands with their own receipts', async () => {
    const p = processorOf();
    const journal: Entry[] = [];
    await commit(p, set(1, 1, 'A1', 41, { selectionBefore: oneCell(0, 0, SHEET) }), journal);
    const undo = await commit(p, bytes(history('undo', 2, 2)), journal);
    expect(undo.receipt).toMatchObject({ kind: 'undo', revision: 3, outcome: 'accepted' });
    expect(undo.change).toMatchObject({ history: 'moved', selection: oneCell(0, 0, SHEET) });
    const redo = await commit(p, bytes(history('redo', 3, 3)), journal);
    expect(redo.receipt).toMatchObject({ kind: 'redo', revision: 4 });
    const none = await p.prepare(bytes(history('redo', 4, 4)));
    expect(none).toEqual({
      kind: 'refused',
      code: 'store-refused',
      storeCode: 'nothing-to-redo',
      revision: 4,
    });
    // The refusal used no id.
    expect(p.lastRequestId).toBe(3);
    expect(expectPrepared(await p.prepare(bytes(history('undo', 4, 4)))).receipt.requestId).toBe(
      4 as never
    );
  });

  test('a committed synthetic fixture file: edit, retry and replay', async () => {
    const path = join(import.meta.dir, '../../../../../fixtures/basic-values.xlsx');
    const data = new Uint8Array(readFileSync(path));
    const p = processorOf(writerOf(data));
    const journal: Entry[] = [];
    const text = { type: 'string', value: '\uFEFFx' };
    const input = bytes(edit(1, 1, [setValue('A2', text, 'Values')]));
    const out = await commit(p, input, journal);
    expect(out.receipt).toMatchObject({ revision: 2, outcome: 'accepted' });
    // The stored number 42 in A2 is replaced; the same number again is a no-op.
    const again = await commit(p, bytes(edit(2, 2, [setValue('A2', text, 'Values')])), journal);
    expect(again.receipt.outcome).toBe('no-op');
    expect(await p.prepare(input)).toEqual({ kind: 'duplicate', receipt: out.receipt });
    const q = processorOf(writerOf(data));
    for (const e of journal) expect(await q.replay(e.record, e)).toBe(true);
    expect(q.snapshot()).toEqual(p.snapshot());
  });
});

describe('refusals', () => {
  test('decode, window and store refusals use no id and keep the revision', async () => {
    const p = processorOf();
    const journal: Entry[] = [];
    await commit(p, set(1, 1, 'A1', 41), journal);
    const cases: [Uint8Array, Partial<Extract<PrepareOutcome, { kind: 'refused' }>>][] = [
      [bytes('{'), { code: 'malformed', field: 'body' }],
      [
        bytes({ ...edit(2, 2, [setValue('A1', number(1))]), generation: 'b'.repeat(32) }),
        { code: 'stale-generation' },
      ],
      [set(3, 2, 'A1', 1), { code: 'request-gap' }],
      [set(2, 1, 'A1', 1), { code: 'stale-revision' }],
      [set(1, 1, 'A1', 42), { code: 'request-reused' }],
      [
        bytes(edit(2, 2, [{ op: 'setFullCalcOnLoad' }])),
        { code: 'internal-operation', field: 'op' },
      ],
      [
        bytes(edit(2, 2, [setValue('A1', number(1), 'Missing')])),
        { code: 'store-refused', storeCode: 'unknown-sheet' },
      ],
      [
        bytes(edit(2, 2, [setValue('A1', { type: 'formula', text: 'SUM(' })])),
        { code: 'store-refused' },
      ],
    ];
    for (const [input, expected] of cases) {
      const out = await p.prepare(input);
      expect(out).toMatchObject({ kind: 'refused', revision: 2, ...expected });
    }
    expect(p.lastRequestId).toBe(1);
    expect(p.state).toBe('ready');
    expect(expectPrepared(await p.prepare(set(2, 2, 'A1', 3))).receipt.requestId).toBe(2 as never);
  });

  test('a locked cell of a protected sheet is a store refusal', async () => {
    const data = buildXlsx({
      sheets: [
        { name: SHEET, rows: row(1, [c('A1', 1)]), beforeMerges: '<sheetProtection sheet="1"/>' },
      ],
    });
    const p = processorOf(writerOf(data));
    expect(await p.prepare(set(1, 1, 'A1', 5))).toEqual({
      kind: 'refused',
      code: 'store-refused',
      storeCode: 'locked',
      revision: 1,
    });
    expect(p.lastRequestId).toBe(0);
  });

  test('a failing digest port is a refusal and uses no id', async () => {
    const bad: DigestPort = async () => new Uint8Array(3);
    const p = processorOf(writerOf(), { digest: bad });
    expect(await p.prepare(set(1, 1, 'A1', 5))).toMatchObject({
      kind: 'refused',
      code: 'digest-failed',
    });
    expect(p.state).toBe('ready');
    expect(p.counters().refused['digest-failed']).toBe(1);
  });

  test('a record past the limit is refused and the writer stays usable', async () => {
    const p = processorOf(writerOf(), {
      limits: commandLimits({ maxInputBytes: 400, maxRecordBytes: 400 })!,
    });
    const long = bytes(edit(1, 1, [setValue('A1', { type: 'string', value: 'x'.repeat(150) })]));
    expect(long.length).toBeLessThan(400);
    expect(await p.prepare(long)).toMatchObject({ kind: 'refused', code: 'too-large' });
  });

  test('one step at a time: busy while working and while pending', async () => {
    const p = processorOf();
    const first = p.prepare(set(1, 1, 'A1', 5));
    expect(p.state).toBe('working');
    expect(await p.prepare(set(1, 1, 'A1', 5))).toMatchObject({ code: 'busy' });
    expect(p.snapshot()).toBeNull();
    expect(p.confirm(1)).toBe(false);
    expect(await p.replay(new Uint8Array(1), { sequence: 1, requestId: 1, revision: 2 })).toBe(
      false
    );
    expectPrepared(await first);
    expect(await p.prepare(set(2, 2, 'A1', 6))).toMatchObject({ code: 'busy' });
    expect(p.state).toBe('pending');
  });
});

describe('confirm and abandon', () => {
  test('confirm validates the sequence and keeps the command on a bad one', async () => {
    const p = processorOf();
    expect(p.confirm(1)).toBe(false);
    const journal: Entry[] = [];
    await commit(p, set(1, 1, 'A1', 5), journal);
    expectPrepared(await p.prepare(set(2, 2, 'A1', 6)));
    for (const bad of [0, -1, 1.5, 1, Number.MAX_SAFE_INTEGER + 1, Number.NaN])
      expect(p.confirm(bad)).toBe(false);
    expect(p.state).toBe('pending');
    expect(p.counters().confirmFaults).toBe(6);
    expect(p.confirm(2)).toBe(true);
    expect(p.lastSequence).toBe(2);
  });

  test('abandon of an applied edit disposes the writer and closes the processor', async () => {
    const w = writerOf();
    const p = processorOf(w);
    expectPrepared(await p.prepare(set(1, 1, 'A1', 5)));
    p.abandon();
    expect(p.state).toBe('closed');
    expect(w.state).toBe('disposed');
    expect(await p.prepare(set(1, 1, 'A1', 5))).toMatchObject({ code: 'closed' });
    expect(p.snapshot()).toBeNull();
    expect(p.status().retainedSince).toBeNull();
  });

  test('abandon of a no-op that moved nothing keeps the session, and the id stays free', async () => {
    const p = processorOf();
    const same = expectPrepared(await p.prepare(set(1, 1, 'A1', 1)));
    expect(same.receipt.outcome).toBe('no-op');
    p.abandon();
    expect(p.state).toBe('ready');
    expect(p.lastRequestId).toBe(0);
    const other = expectPrepared(await p.prepare(set(1, 1, 'A1', 9)));
    expect(other.receipt).toMatchObject({ requestId: 1, outcome: 'accepted' });
    p.abandon();
    p.abandon();
    expect(p.counters().abandoned).toBe(2);
  });
});

describe('teardown and divergence', () => {
  test('close while pending drops the command, disposes the writer, and refuses later calls', async () => {
    const w = writerOf();
    const p = processorOf(w);
    expectPrepared(await p.prepare(set(1, 1, 'A1', 5)));
    p.close();
    p.close();
    expect(p.counters().closes).toBe(1);
    expect(w.state).toBe('disposed');
    expect(p.confirm(1)).toBe(false);
    expect(await p.replay(new Uint8Array(1), { sequence: 1, requestId: 1, revision: 2 })).toBe(
      false
    );
    expect(p.status()).toMatchObject({ state: 'closed', pending: null });
  });

  test('close during the digest wins: nothing reaches the writer', async () => {
    let release!: () => void;
    const slow: DigestPort = (b) =>
      new Promise((resolve) => {
        release = () => resolve(nodeDigest(b));
      });
    const w = writerOf();
    const p = processorOf(w, { digest: slow });
    const out = p.prepare(set(1, 1, 'A1', 5));
    p.close();
    release();
    expect(await out).toMatchObject({ kind: 'refused', code: 'closed' });
    expect(w.counters().prepared).toBe(0);
  });

  test('a writer used outside the processor is a divergence that closes it', async () => {
    const w = writerOf();
    const p = processorOf(w);
    expect(w.prepare({ kind: 'undo', baseRevision: 1 }).ok).toBe(false);
    const side = w.prepare({
      kind: 'edit',
      baseRevision: 1,
      ops: [{ op: 'setCellValue', sheet: SHEET, ref: 'A1', value: { type: 'number', value: 3 } }],
      selectionBefore: null,
      selectionAfter: null,
    });
    expect(side.ok).toBe(true);
    expect(await p.prepare(set(1, 1, 'A1', 5))).toMatchObject({ code: 'diverged' });
    expect(p.state).toBe('closed');
    expect(w.state).toBe('disposed');
  });

  test('a writer disposed outside the processor closes it', async () => {
    const w = writerOf();
    const p = processorOf(w);
    w.dispose();
    expect(await p.prepare(set(1, 1, 'A1', 5))).toMatchObject({ code: 'disposed' });
    expect(p.state).toBe('closed');
  });
});

describe('event order', () => {
  test('a subscriber sees the change once, after the receipt is recorded, and cannot reenter', async () => {
    const w = writerOf();
    const p = processorOf(w);
    const log: string[] = [];
    let inner: Promise<PrepareOutcome> | null = null;
    w.subscribe((change) => {
      log.push(`change ${change.toRevision} id=${p.lastRequestId} state=${p.state}`);
      expect(p.snapshot()).toBeNull();
      expect(p.confirm(99)).toBe(false);
      inner = p.prepare(set(2, 2, 'A1', 6));
    });
    expectPrepared(await p.prepare(set(1, 1, 'A1', 5)));
    log.push('prepared');
    expect(p.confirm(1)).toBe(true);
    log.push('confirmed');
    expect(log).toEqual(['prepared', 'change 2 id=1 state=working', 'confirmed']);
    expect(await inner!).toMatchObject({ code: 'busy' });
    expect(p.state).toBe('ready');
  });

  test('a subscriber that closes the processor keeps the durable receipt', async () => {
    const w = writerOf();
    const p = processorOf(w);
    w.subscribe(() => p.close());
    const out = expectPrepared(await p.prepare(set(1, 1, 'A1', 5)));
    expect(p.confirm(1)).toBe(true);
    expect(p.state).toBe('closed');
    expect(p.status()).toMatchObject({ lastRequestId: 1, revision: out.receipt.revision });
  });
});

describe('replay', () => {
  async function session(steps: Uint8Array[]) {
    const p = processorOf();
    const journal: Entry[] = [];
    for (const step of steps) await commit(p, step, journal);
    return { p, journal };
  }

  const STEPS = (): Uint8Array[] => [
    set(1, 1, 'A1', 41, {
      selectionBefore: oneCell(0, 0, SHEET),
      selectionAfter: oneCell(1, 0, SHEET),
    }),
    set(2, 2, 'A1', 41),
    bytes(edit(3, 2, [setValue('C3', { type: 'date', iso: '2024-03-01' }, SHEET)])),
    bytes(history('undo', 4, 3)),
    bytes(history('undo', 5, 4)),
    bytes(history('redo', 6, 5)),
    bytes(edit(7, 6, [setValue('D4', { type: 'string', value: '\uFEFF=1' }, SHEET)])),
  ];

  async function replayAll(p: CommandProcessor, entries: readonly Entry[]) {
    for (const e of entries) expect(await p.replay(e.record, e)).toBe(true);
  }

  test('replay from the open image rebuilds content, history and receipts', async () => {
    const { p, journal } = await session(STEPS());
    const w2 = writerOf();
    const changes: WriterChange[] = [];
    w2.subscribe((change) => changes.push(change));
    const q = processorOf(w2);
    await replayAll(q, journal);
    expect(q.status()).toEqual({ ...p.status() });
    expect(q.snapshot()).toEqual(p.snapshot());
    expect(changes.every((ch) => ch.replayed)).toBe(true);
    expect(changes.map((ch) => ch.sequence)).toEqual(
      journal.filter((e, i) => i !== 1).map((e) => e.sequence)
    );
    // A retry of every request after recovery is a duplicate.
    for (const [i, step] of STEPS().entries()) {
      const out = await q.prepare(step);
      expect(out.kind).toBe('duplicate');
      expect((out as { receipt: EditReceipt }).receipt.requestId).toBe((i + 1) as never);
    }
    expect(q.counters().replayed).toBe(7);
  });

  test('replay from a checkpoint and its receipt snapshot', async () => {
    const steps = STEPS();
    const w = writerOf();
    const p = processorOf(w);
    const journal: Entry[] = [];
    for (const step of steps.slice(0, 3)) await commit(p, step, journal);
    // The checkpoint of revision 3 after request 3. Its image has empty history stacks, so the
    // undo after it cannot replay from it: the journal promotes a base only past retained history.
    const early = { image: w.checkpoint()!, receipts: p.snapshot()! };
    for (const step of steps.slice(3, 6)) await commit(p, step, journal);
    const late = { image: w.checkpoint()!, receipts: p.snapshot()! };
    await commit(p, steps[6]!, journal);
    const q = processorOf(writerOf(late.image.bytes, late.image.revision), {
      snapshot: late.receipts,
    });
    await replayAll(q, journal.slice(6));
    expect(q.revision).toBe(p.revision);
    expect(q.snapshot()).toEqual(p.snapshot());
    expect(q.lastRequestId).toBe(7);
    const r = processorOf(writerOf(early.image.bytes, early.image.revision), {
      snapshot: early.receipts,
    });
    expect(await r.replay(journal[3]!.record, journal[3]!)).toBe(false);
    expect(r.state).toBe('closed');
  });

  test('mismatches stop the replay and close the processor', async () => {
    const { journal } = await session(STEPS().slice(0, 3));
    const e = journal;
    const fresh = () => processorOf();
    const cases: [string, (q: CommandProcessor) => Promise<boolean>][] = [
      ['out of order', (q) => q.replay(e[1]!.record, e[1]!)],
      ['other request id', (q) => q.replay(e[0]!.record, { ...e[0]!, requestId: 2 })],
      ['other revision', (q) => q.replay(e[0]!.record, { ...e[0]!, revision: 3 })],
      ['bad sequence', (q) => q.replay(e[0]!.record, { ...e[0]!, sequence: 0 })],
      ['fraction', (q) => q.replay(e[0]!.record, { ...e[0]!, requestId: 1.5 })],
      ['no expectation', (q) => q.replay(e[0]!.record, null as never)],
      [
        'damaged bytes',
        (q) => q.replay(new Uint8Array([...e[0]!.record.slice(0, -1), 0x20]), e[0]!),
      ],
      ['empty bytes', (q) => q.replay(new Uint8Array(0), e[0]!)],
    ];
    for (const [name, run] of cases) {
      const q = fresh();
      expect([name, await run(q)]).toEqual([name, false]);
      expect([name, q.state]).toEqual([name, 'closed']);
      expect(q.counters().replayFaults).toBe(1);
    }
    // A sequence that does not grow.
    const q = fresh();
    expect(await q.replay(e[0]!.record, e[0]!)).toBe(true);
    expect(await q.replay(e[1]!.record, { ...e[1]!, sequence: e[0]!.sequence })).toBe(false);
  });

  test('a writer that computes another outcome than the record is a fault', async () => {
    const { journal } = await session(STEPS().slice(0, 1));
    // A base where A1 already holds 41: the record says accepted, the writer finds a no-op.
    const other = buildXlsx({
      sheets: [{ name: SHEET, rows: row(1, [c('A1', 41), c('B1', 2, { f: 'A1+1' })]) }],
    });
    const w = writerOf(other);
    const q = processorOf(w);
    expect(await q.replay(journal[0]!.record, journal[0]!)).toBe(false);
    expect(q.state).toBe('closed');
    expect(w.state).toBe('disposed');
  });

  test('a record of another session order is refused by the window before the writer', async () => {
    const { journal } = await session(STEPS().slice(0, 2));
    const w = writerOf();
    const q = processorOf(w);
    expect(await q.replay(journal[0]!.record, journal[0]!)).toBe(true);
    const before = w.counters().prepared;
    expect(await q.replay(journal[0]!.record, { ...journal[0]!, sequence: 9 })).toBe(false);
    expect(w.counters().prepared).toBe(before);
  });

  test('replay is refused while a command is held, without closing', async () => {
    const { journal } = await session(STEPS().slice(0, 1));
    const q = processorOf();
    expectPrepared(await q.prepare(set(1, 1, 'A1', 7)));
    expect(await q.replay(journal[0]!.record, journal[0]!)).toBe(false);
    expect(q.state).toBe('pending');
  });
});

describe('snapshots and counters', () => {
  test('the snapshot is canonical and decodes', async () => {
    const p = processorOf();
    expect(decodeSnapshot(p.snapshot()!) as unknown).toEqual({
      ok: true,
      snapshot: { revision: 1, lastRequestId: 0, receipts: [] },
    });
    const journal: Entry[] = [];
    await commit(p, set(1, 1, 'A1', 5), journal);
    const snap = decodeSnapshot(p.snapshot()!);
    if (!snap.ok) throw new Error(snap.fault);
    expect(encodeSnapshot(snap.snapshot)).toEqual(p.snapshot()!);
    expect(snap.snapshot.receipts.length).toBe(1);
  });

  test('counters hold numbers only', async () => {
    const p = processorOf();
    const journal: Entry[] = [];
    await commit(p, set(1, 1, 'A1', 5), journal);
    await p.prepare(bytes('x'));
    const counts = p.counters();
    const walk = (v: unknown): void => {
      if (typeof v === 'object' && v !== null) for (const x of Object.values(v)) walk(x);
      else expect(typeof v).toBe('number');
    };
    walk(counts);
    expect(counts).toMatchObject({ prepares: 2, prepared: 1, confirmed: 1 });
    expect(counts.refused.malformed).toBe(1);
  });
});

/** A writer that answers as the real one, except where a test makes it lie. */
function lying(
  real: WorkbookWriter,
  over: {
    readonly prepare?: (input: WriterInput, real: WorkbookWriter) => PrepareResult;
    readonly commit?: (result: CommitResult) => CommitResult;
    readonly replay?: (result: ReplayResult) => ReplayResult;
  }
): WorkbookWriter {
  return {
    get state() {
      return real.state;
    },
    get revision() {
      return real.revision;
    },
    get storeRevision() {
      return real.storeRevision;
    },
    prepare: (input) => (over.prepare ? over.prepare(input, real) : real.prepare(input)),
    commit: (ticket, durable) => {
      const result = real.commit(ticket, durable);
      return over.commit ? over.commit(result) : result;
    },
    abandon: (ticket) => real.abandon(ticket),
    replay: (input, record) => {
      const result = real.replay(input, record);
      return over.replay ? over.replay(result) : result;
    },
    retainedSince: () => real.retainedSince(),
    history: () => real.history(),
    view: () => real.view(),
    checkpoint: () => real.checkpoint(),
    subscribe: (listener) => real.subscribe(listener),
    counters: () => real.counters(),
    dispose: () => real.dispose(),
  };
}

describe('writer answers that do not fit', () => {
  const refusal = (code: WriterRefusalCode) => (_: WriterInput, real: WorkbookWriter) =>
    ({ ok: false, code, revision: real.revision }) as PrepareResult;

  test('allowlist refusals of the writer pass through and keep the session', async () => {
    for (const code of ['unsupported-operation', 'too-many-ops', 'malformed'] as const) {
      const real = writerOf();
      const p = processorOf(lying(real, { prepare: refusal(code) }));
      expect(await p.prepare(set(1, 1, 'A1', 5))).toMatchObject({
        kind: 'refused',
        code,
        revision: 1,
      });
      expect([code, p.state, real.state, p.lastRequestId]).toEqual([code, 'ready', 'ready', 0]);
    }
  });

  test('a writer fault or a writer out of step closes the processor', async () => {
    for (const [code, expected] of [
      ['disposed', 'disposed'],
      ['busy', 'diverged'],
      ['stale-revision', 'diverged'],
    ] as const) {
      const real = writerOf();
      const p = processorOf(lying(real, { prepare: refusal(code) }));
      expect(await p.prepare(set(1, 1, 'A1', 5))).toMatchObject({
        kind: 'refused',
        code: expected,
      });
      expect([code, p.state, real.state]).toEqual([code, 'closed', 'disposed']);
    }
  });

  test('a prepared answer with other revisions closes the processor', async () => {
    const wrong: ((p: Prepared) => Prepared)[] = [
      (p) => ({ ...p, revision: (p.revision + 1) as never }),
      (p) => ({ ...p, outcome: 'no-op' }),
      (p) => ({
        ...p,
        baseRevision: (p.baseRevision + 1) as never,
      }),
    ];
    for (const change of wrong) {
      const real = writerOf();
      const p = processorOf(
        lying(real, {
          prepare: (input, w) => {
            const r = w.prepare(input);
            return r.ok ? change(r) : r;
          },
        })
      );
      expect(await p.prepare(set(1, 1, 'A1', 5))).toMatchObject({
        kind: 'refused',
        code: 'diverged',
      });
      expect(p.state).toBe('closed');
      expect(real.state).toBe('disposed');
      expect(p.lastRequestId).toBe(0);
    }
  });

  test('the change summary is a copy with only its own fields', async () => {
    const real = writerOf();
    const p = processorOf(
      lying(real, {
        prepare: (input, w) => {
          const r = w.prepare(input);
          if (!r.ok) return r;
          return {
            ...r,
            history: 'cleared',
            stepRefused: 'locked',
            selection: { ...oneCell(2, 3, SHEET), extra: 'x' } as never,
            changed: { ...r.changed, extra: 1 } as never,
          };
        },
      })
    );
    const out = expectPrepared(await p.prepare(set(1, 1, 'A1', 5)));
    expect(out.change as unknown).toStrictEqual({
      changed: {
        parts: out.change.changed.parts,
        cells: 1,
        rows: 0,
        effects: out.change.changed.effects,
        wholeWorkbook: false,
      },
      history: 'cleared',
      stepRefused: 'locked',
      selection: oneCell(2, 3, SHEET),
    });
    expect(Object.isFrozen(out.change.selection)).toBe(true);
  });

  test('a commit answer with another revision closes the processor', async () => {
    const real = writerOf();
    const p = processorOf(
      lying(real, { commit: (r) => (r.ok ? { ok: true, revision: (r.revision + 4) as never } : r) })
    );
    expectPrepared(await p.prepare(set(1, 1, 'A1', 5)));
    expect(p.confirm(1)).toBe(false);
    expect(p.state).toBe('closed');
    expect(p.counters().confirmFaults).toBe(1);
  });

  test('a replay answer with another revision is a fault', async () => {
    const source = processorOf();
    const journal: Entry[] = [];
    await commit(source, set(1, 1, 'A1', 5), journal);
    const p = processorOf(
      lying(writerOf(), {
        replay: (r) => (r.ok ? { ok: true, revision: (r.revision + 3) as never } : r),
      })
    );
    expect(await p.replay(journal[0]!.record, journal[0]!)).toBe(false);
    expect(p.state).toBe('closed');
  });
});

describe('checks before the writer', () => {
  test('a duplicate while the writer is out of step is not answered', async () => {
    const w = writerOf();
    const p = processorOf(w);
    const journal: Entry[] = [];
    await commit(p, set(1, 1, 'A1', 5), journal);
    const side = w.prepare({ kind: 'undo', baseRevision: 2 });
    expect(side.ok).toBe(true);
    expect(await p.prepare(set(1, 1, 'A1', 5))).toMatchObject({
      kind: 'refused',
      code: 'diverged',
    });
    expect(p.state).toBe('closed');
  });

  test('a writer that moved outside the processor is out of step', async () => {
    const w = writerOf();
    const p = processorOf(w);
    const side = w.prepare({ kind: 'undo', baseRevision: 1 });
    expect(side.ok).toBe(false);
    const moved = w.prepare({
      kind: 'edit',
      baseRevision: 1,
      ops: [{ op: 'setCellValue', sheet: SHEET, ref: 'A1', value: { type: 'number', value: 8 } }],
      selectionBefore: null,
      selectionAfter: null,
    });
    if (!moved.ok) throw new Error('expected prepared');
    expect(w.commit(moved.ticket, { sequence: 1 }).ok).toBe(true);
    expect(await p.prepare(set(1, 1, 'A1', 5))).toMatchObject({ code: 'diverged' });
    expect(p.snapshot()).toBeNull();
  });

  test('replay numbers and order are checked before the writer works', async () => {
    const source = processorOf();
    const journal: Entry[] = [];
    await commit(source, set(1, 1, 'A1', 41), journal);
    await commit(source, set(2, 2, 'A1', 41), journal);
    const e = journal;
    // A bad sequence: the writer is never asked.
    for (const sequence of [0, -2, 1.5, Number.MAX_SAFE_INTEGER + 2]) {
      const w = writerOf();
      const q = processorOf(w);
      expect(await q.replay(e[0]!.record, { ...e[0]!, sequence })).toBe(false);
      expect(w.counters().prepared).toBe(0);
    }
    // A sequence that does not grow.
    {
      const w = writerOf();
      const q = processorOf(w);
      expect(await q.replay(e[0]!.record, { ...e[0]!, sequence: 5 })).toBe(true);
      expect(await q.replay(e[1]!.record, { ...e[1]!, sequence: 5 })).toBe(false);
      expect(w.counters().prepared).toBe(1);
    }
    // A no-op record twice: its base matches, its request id does not.
    {
      const w = writerOf();
      const q = processorOf(w);
      expect(await q.replay(e[0]!.record, e[0]!)).toBe(true);
      expect(await q.replay(e[1]!.record, e[1]!)).toBe(true);
      expect(await q.replay(e[1]!.record, { ...e[1]!, sequence: 9 })).toBe(false);
      expect(w.counters().prepared).toBe(2);
    }
  });

  test('a record with the next request id on another base is refused before the writer', async () => {
    // Session A: request 1 changes A1. Session B: request 1 is a no-op, request 2 on base 1.
    const a = processorOf();
    const ja: Entry[] = [];
    await commit(a, set(1, 1, 'A1', 41), ja);
    const b = processorOf();
    const jb: Entry[] = [];
    await commit(b, set(1, 1, 'A1', 1), jb);
    await commit(b, set(2, 1, 'A1', 7), jb);
    const w = writerOf();
    const q = processorOf(w);
    expect(await q.replay(ja[0]!.record, ja[0]!)).toBe(true);
    expect(await q.replay(jb[1]!.record, jb[1]!)).toBe(false);
    expect(w.counters().refused).toEqual({});
    expect(w.counters().prepared).toBe(1);
  });

  test('a bad snapshot is refused even at revision 1', () => {
    expect(commandProcessor(writerOf(), GEN, { snapshot: bytes('{}') })).toBeNull();
    expect(commandProcessor(writerOf(), GEN, { snapshot: new Uint8Array(0) })).toBeNull();
  });
});
