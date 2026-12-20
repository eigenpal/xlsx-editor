/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The worker writer (server task 2.3): two-phase commands, no-ops, the allowlist, protection,
// atomic refusal, undo and redo with selections, buffered changes, the journal sequences of the
// retained history, replay, and the committed read view. Small synthetic workbooks only.
import { describe, expect, test } from 'bun:test';
import { readZip } from '@eigenpal/ooxml-core';
import { saveXlsx, type CellInput, type HistorySelection } from '@xlsx-editor.dev/core/store';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { snapshotState } from '../../workbook-source/snapshot';
import { readableRevision } from '../reader';
import type { Prepared, WriterChange, WriterInput } from '../types';
import { openWriter, type WorkbookWriter } from '../writer';

const book = (): Uint8Array =>
  buildXlsx({
    calcPr: 'calcId="191029"',
    sheets: [{ name: 'S', rows: row(1, [c('A1', 1), c('B1', 2, { f: 'A1+1' })]) }],
  });

function open(bytes = book(), revision = 1, limits = {}): WorkbookWriter {
  const r = openWriter(bytes, revision, limits);
  if (!r.ok) throw new Error(r.refusal);
  return r.writer;
}
const num = (value: number) => ({ type: 'number', value }) as const;
const edit = (
  base: number,
  ref: string,
  value: CellInput,
  selections: { before?: HistorySelection; after?: HistorySelection } = {}
): WriterInput => ({
  kind: 'edit',
  baseRevision: base,
  ops: [{ op: 'setCellValue', sheet: 'S', ref, value }],
  selectionBefore: selections.before ?? null,
  selectionAfter: selections.after ?? null,
});
function prepared(w: WorkbookWriter, input: WriterInput): Prepared {
  const p = w.prepare(input);
  if (!p.ok) throw new Error(`${p.code} ${p.storeCode ?? ''}`);
  return p;
}
/** Prepare and commit one command, as the supervisor does after a durable journal answer. */
let sequence = 0;
function apply(w: WorkbookWriter, input: WriterInput): Prepared {
  const p = prepared(w, input);
  sequence += 1;
  const done = w.commit(p.ticket, { sequence });
  if (!done.ok) throw new Error(done.fault);
  return p;
}
/** The stored value of A1 as the committed view reads it. */
function a1(w: WorkbookWriter): unknown {
  const read = readableRevision(w.view()!).cells(
    0,
    { r0: 0, c0: 0, r1: 0, c1: 0 },
    { row: 0, col: 0 },
    10,
    4096
  );
  if (typeof read === 'string') throw new Error(read);
  return read.cells[0]?.value;
}
const sel = (r: number, col: number): HistorySelection => ({
  sheet: 'S',
  range: [r, col, r, col],
  active: { row: r, col },
  anchor: { row: r, col },
  focus: { row: r, col },
});

describe('open', () => {
  test('starts at the given logical revision, with a view and no history', () => {
    const w = open(book(), 7);
    expect([w.revision, w.state, w.retainedSince()]).toEqual([7, 'ready', null]);
    expect(w.history()).toEqual({ canUndo: false, canRedo: false, entries: 0 });
    expect(readableRevision(w.view()!).revision).toBe(7);
    expect(readableRevision(w.view()!).facts().evaluations).toBe(0);
  });

  test('refuses bad bytes, a limit above 64 MiB and a revision below 1', () => {
    expect(openWriter(new Uint8Array([1, 2, 3]), 1)).toEqual({
      ok: false,
      refusal: 'unreadable-package',
    });
    expect(openWriter(book(), 1, { historyBytes: 64 * 2 ** 20 + 1 })).toEqual({
      ok: false,
      refusal: 'bad-limit',
    });
    expect(openWriter(book(), 1, { maxOps: 0 })).toEqual({ ok: false, refusal: 'bad-limit' });
    expect(openWriter(book(), 0)).toEqual({ ok: false, refusal: 'bad-revision' });
  });
});

describe('prepare and commit', () => {
  test('an edit stays invisible until its durable commit, then releases one change', () => {
    const w = open();
    const seen: WriterChange[] = [];
    w.subscribe((change) => seen.push(change));
    const p = prepared(w, edit(1, 'A1', num(5)));
    expect(p).toMatchObject({
      baseRevision: 1,
      revision: 2,
      outcome: 'accepted',
      history: 'added',
    });
    expect(p.changed).toMatchObject({ cells: 1, wholeWorkbook: false });
    // No partial state: the revision, the view and the subscribers wait for the commit.
    expect([w.revision, w.state, seen.length]).toEqual([1, 'pending', 0]);
    expect(a1(w)).toEqual({ kind: 'number', value: 1 });
    expect(w.prepare(edit(1, 'A1', num(6)))).toMatchObject({
      ok: false,
      code: 'busy',
      revision: 1,
    });
    expect<unknown>(w.commit(p.ticket, { sequence: 1 })).toEqual({ ok: true, revision: 2 });
    expect(a1(w)).toEqual({ kind: 'number', value: 5 });
    expect(seen).toHaveLength(1);
    expect(seen[0]).toMatchObject({ fromRevision: 1, toRevision: 2, sequence: 1, replayed: false });
    expect(seen[0]!.change.origin).toBe('user');
    expect<number>(w.storeRevision).toBe(1);
    expect(w.history()).toMatchObject({ canUndo: true, canRedo: false });
  });

  test('a sequence that does not increase is refused, and the ticket stays', () => {
    const w = open();
    const p = prepared(w, edit(1, 'A1', num(5)));
    expect<unknown>(w.commit(p.ticket, { sequence: 0 })).toEqual({
      ok: false,
      fault: 'bad-sequence',
    });
    expect<unknown>(w.commit({} as Prepared['ticket'], { sequence: 1 })).toEqual({
      ok: false,
      fault: 'unknown-ticket',
    });
    expect<unknown>(w.commit(p.ticket, { sequence: 3 })).toEqual({ ok: true, revision: 2 });
    const q = prepared(w, edit(2, 'A1', num(6)));
    expect<unknown>(w.commit(q.ticket, { sequence: 3 })).toEqual({
      ok: false,
      fault: 'bad-sequence',
    });
  });

  test('a stale base revision is refused before any other check', () => {
    const w = open();
    expect<unknown>(w.prepare(edit(2, 'A1', num(5)))).toEqual({
      ok: false,
      code: 'stale-revision',
      revision: 1,
    });
    expect(w.counters().refused).toEqual({ 'stale-revision': 1 });
  });

  test('an equal value is a no-op: the revision stays, and abandon keeps the writer', () => {
    const w = open();
    const p = prepared(w, edit(1, 'A1', num(1)));
    expect(p).toMatchObject({ outcome: 'no-op', revision: 1, history: 'unchanged' });
    expect(p.changed).toEqual({ parts: 0, cells: 0, rows: 0, effects: 0, wholeWorkbook: false });
    expect(w.abandon(p.ticket)).toBe('ready');
    const q = prepared(w, edit(1, 'A1', num(1)));
    expect<unknown>(w.commit(q.ticket, { sequence: 1 })).toEqual({ ok: true, revision: 1 });
    expect(w.counters()).toMatchObject({ noOps: 1, released: 0, abandoned: 1 });
  });

  test('abandon after a change disposes the writer, and nothing is visible', () => {
    const w = open();
    const p = prepared(w, edit(1, 'A1', num(5)));
    expect(w.abandon(p.ticket)).toBe('disposed');
    expect([w.state, w.view()]).toEqual(['disposed', null]);
    expect(w.prepare(edit(1, 'A1', num(5)))).toMatchObject({ ok: false, code: 'disposed' });
  });
});

describe('the order of released changes', () => {
  test('a listener that commits the next command: each change reaches every listener in order', () => {
    const w = open();
    const first: number[] = [];
    const second: number[] = [];
    let nested: unknown;
    w.subscribe((change) => {
      first.push(change.toRevision);
      if (change.toRevision !== 2) return;
      const p = prepared(w, edit(2, 'A1', num(7)));
      nested = w.commit(p.ticket, { sequence: 2 });
    });
    w.subscribe((change) => second.push(change.toRevision));
    const p = prepared(w, edit(1, 'A1', num(6)));
    // Each commit gives its own revision, also when a listener committed the next one.
    expect<unknown>(w.commit(p.ticket, { sequence: 1 })).toEqual({ ok: true, revision: 2 });
    expect(nested).toEqual({ ok: true, revision: 3 });
    expect({ first, second }).toEqual({ first: [2, 3], second: [2, 3] });
    expect(a1(w)).toEqual({ kind: 'number', value: 7 });
    expect(w.counters()).toMatchObject({ released: 2, committed: 2, listenerErrors: 0 });
  });

  test('a listener cannot start a replay while the writer delivers a commit', () => {
    const w = open();
    const heard: number[] = [];
    let nested: unknown;
    w.subscribe((change) => {
      if (change.toRevision === 2)
        nested = w.replay(edit(2, 'A1', num(7)), { revision: 3, outcome: 'accepted', sequence: 2 });
    });
    w.subscribe((change) => heard.push(change.toRevision));
    const p = prepared(w, edit(1, 'A1', num(6)));
    expect<unknown>(w.commit(p.ticket, { sequence: 1 })).toEqual({ ok: true, revision: 2 });
    // The refusal keeps the writer: the next live command prepares.
    expect(nested).toEqual({ ok: false, fault: 'busy' });
    expect(heard).toEqual([2]);
    expect(w.state).toBe('ready');
    expect(w.counters()).toMatchObject({ replayed: 0, replayFaults: 1 });
    // The control: after the delivery, the same replay record applies.
    const replayed = w.replay(edit(2, 'A1', num(7)), {
      revision: 3,
      outcome: 'accepted',
      sequence: 2,
    });
    expect<unknown>(replayed).toEqual({ ok: true, revision: 3 });
    expect(heard).toEqual([2, 3]);
  });
});

describe('the allowlist', () => {
  const base = {
    kind: 'edit',
    baseRevision: 1,
    selectionBefore: null,
    selectionAfter: null,
  } as const;
  const bad = (ops: unknown[]) => ({ ...base, ops }) as unknown as WriterInput;

  test('only setCellValue with an allowed value type reaches the store', () => {
    const w = open();
    for (const op of [
      'clearValues',
      'setFullCalcOnLoad',
      'dropCalcChain',
      'restoreRow',
      'restoreParts',
    ])
      expect(w.prepare(bad([{ op, sheet: 'S', ref: 'A1' }]))).toMatchObject({
        code: 'unsupported-operation',
      });
    expect(
      w.prepare(bad([{ op: 'setCellValue', sheet: 'S', ref: 'A1', value: { type: 'rich' } }]))
    ).toMatchObject({
      code: 'unsupported-operation',
    });
    expect(
      w.prepare(
        bad([{ op: 'setCellValue', sheet: 'S', ref: 'A1', value: { type: 'number', value: '5' } }])
      )
    ).toMatchObject({
      code: 'malformed',
    });
    expect(
      w.prepare(bad([{ op: 'setCellValue', sheet: 'S', ref: 1, value: num(1) }]))
    ).toMatchObject({ code: 'malformed' });
    expect(w.prepare({ kind: 'merge', baseRevision: 1 } as unknown as WriterInput)).toMatchObject({
      code: 'malformed',
    });
    expect(w.state).toBe('ready');
  });

  test('too many ops are refused', () => {
    const w = open(book(), 1, { maxOps: 2 });
    const op = { op: 'setCellValue', sheet: 'S', ref: 'A1', value: num(1) };
    expect(w.prepare(bad([op, op, op]))).toMatchObject({ code: 'too-many-ops' });
  });

  test('extra fields are dropped and each field is read once', () => {
    const w = open();
    let reads = 0;
    const value = {
      type: 'number',
      get value() {
        reads += 1;
        return reads === 1 ? 5 : 99;
      },
      node: { injected: true },
    };
    const seen: WriterChange[] = [];
    w.subscribe((change) => seen.push(change));
    const p = prepared(w, bad([{ op: 'setCellValue', sheet: 'S', ref: 'A1', value, extra: 1 }]));
    w.commit(p.ticket, { sequence: 1 });
    expect(reads).toBe(1);
    expect(a1(w)).toEqual({ kind: 'number', value: 5 });
    expect(seen[0]!.change.ops[0]).toEqual({
      op: 'setCellValue',
      sheet: 'S',
      ref: 'A1',
      value: num(5),
    });
  });
});

describe('store checks', () => {
  test('a locked cell of a protected sheet is refused; an unlocked one is edited', () => {
    const bytes = buildXlsx({
      styles: {
        cellXfs: [
          '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0"/></xf>',
        ],
      },
      sheets: [
        {
          name: 'S',
          rows: row(1, [c('A1', 1), c('B1', 2, { s: 1 })]),
          beforeMerges: '<sheetProtection sheet="1"/>',
        },
      ],
    });
    const w = open(bytes);
    expect(w.prepare(edit(1, 'A1', num(5)))).toMatchObject({
      code: 'store-refused',
      storeCode: 'locked',
    });
    expect(prepared(w, edit(1, 'B1', num(5))).outcome).toBe('accepted');
  });

  test('a batch with one bad op changes nothing', () => {
    const w = open();
    const input: WriterInput = {
      kind: 'edit',
      baseRevision: 1,
      ops: [
        { op: 'setCellValue', sheet: 'S', ref: 'A1', value: num(5) },
        { op: 'setCellValue', sheet: 'S', ref: 'A0', value: num(6) },
      ],
      selectionBefore: null,
      selectionAfter: null,
    };
    expect(w.prepare(input)).toMatchObject({
      ok: false,
      code: 'store-refused',
      storeCode: 'bad-reference',
    });
    expect([w.state, w.storeRevision, a1(w)]).toEqual(['ready', 0, { kind: 'number', value: 1 }]);
  });

  test('the history limit of the writer reaches the store', () => {
    const w = open(book(), 1, { historyBytes: 4096 });
    const long = { type: 'string', value: 'x'.repeat(8192) } as const;
    expect(w.prepare(edit(1, 'A1', long))).toMatchObject({
      code: 'store-refused',
      storeCode: 'history-limit',
    });
    expect(open().prepare(edit(1, 'A1', long))).toMatchObject({ ok: true });
  });
});

describe('undo and redo', () => {
  test('restore the selections and create new revisions', () => {
    const w = open();
    apply(w, edit(1, 'A1', num(5), { before: sel(0, 0), after: sel(1, 0) }));
    const u = apply(w, { kind: 'undo', baseRevision: 2 });
    expect(u).toMatchObject({
      revision: 3,
      outcome: 'accepted',
      history: 'moved',
      selection: sel(0, 0),
    });
    expect(u.changed.rows).toBeGreaterThan(0);
    expect(a1(w)).toEqual({ kind: 'number', value: 1 });
    const r = apply(w, { kind: 'redo', baseRevision: 3 });
    expect(r).toMatchObject({ revision: 4, selection: sel(1, 0) });
    expect(a1(w)).toEqual({ kind: 'number', value: 5 });
  });

  test('nothing to undo is a refusal with no ticket', () => {
    const w = open();
    expect(w.prepare({ kind: 'undo', baseRevision: 1 })).toMatchObject({
      ok: false,
      code: 'store-refused',
      storeCode: 'nothing-to-undo',
    });
    expect(w.state).toBe('ready');
  });
});

describe('the journal sequences of the retained history', () => {
  test('the oldest retained entry, after an undo and a new edit', () => {
    const w = open();
    sequence = 0;
    apply(w, edit(1, 'A1', num(5))); // sequence 1
    apply(w, edit(2, 'A1', num(6))); // sequence 2
    expect(w.retainedSince()).toBe(1);
    apply(w, { kind: 'undo', baseRevision: 3 }); // 3: the entry of sequence 2 moves to redo
    apply(w, { kind: 'undo', baseRevision: 4 }); // 4: both on the redo stack
    expect(w.retainedSince()).toBe(1);
    apply(w, edit(5, 'A1', num(7))); // 5: clears the redo stack
    expect(w.retainedSince()).toBe(5);
    expect(w.history()).toEqual({ canUndo: true, canRedo: false, entries: 1 });
  });

  test('at most 200 entries, the oldest dropped first, as the store does', () => {
    const w = open();
    sequence = 0;
    for (let i = 0; i < 201; i += 1) apply(w, edit(i + 1, 'A1', num(100 + i)));
    expect(w.retainedSince()).toBe(2);
    expect(w.history().entries).toBe(200);
  });
});

describe('replay', () => {
  test('rebuilds the revision, the values and both stacks from the journaled commands', () => {
    const a = open();
    const log: {
      input: WriterInput;
      record: { revision: number; outcome: 'accepted' | 'no-op'; sequence: number };
    }[] = [];
    const run = (input: WriterInput) => {
      const p = apply(a, input);
      log.push({ input, record: { revision: p.revision, outcome: p.outcome, sequence } });
    };
    sequence = 10;
    run(edit(1, 'A1', num(5), { before: sel(0, 0), after: sel(0, 1) }));
    run(edit(2, 'A1', num(5))); // a no-op, journaled too
    run(edit(2, 'B1', { type: 'formula', text: 'A1*2' }));
    run({ kind: 'undo', baseRevision: 3 });
    const b = open();
    const seen: WriterChange[] = [];
    b.subscribe((change) => seen.push(change));
    for (const { input, record } of log)
      expect(b.replay(input, record)).toMatchObject({ ok: true });
    expect([b.revision, a1(b), b.retainedSince()]).toEqual([a.revision, a1(a), a.retainedSince()]);
    expect(b.history()).toEqual(a.history());
    expect(seen.every((s) => s.replayed)).toBe(true);
    expect(b.counters()).toMatchObject({ replayed: 4, noOps: 1 });
    // The next undo and redo behave the same on both.
    const ua = prepared(a, { kind: 'undo', baseRevision: 4 });
    const ub = prepared(b, { kind: 'undo', baseRevision: 4 });
    expect(ub).toMatchObject({
      revision: ua.revision,
      selection: ua.selection,
      outcome: ua.outcome,
    });
  });

  test('a record that does not match disposes the writer', () => {
    const outcome = open();
    expect(
      outcome.replay(edit(1, 'A1', num(5)), { revision: 1, outcome: 'no-op', sequence: 1 })
    ).toEqual({
      ok: false,
      fault: 'outcome-mismatch',
    });
    expect(outcome.state).toBe('disposed');
    const revision = open();
    expect(
      revision.replay(edit(1, 'A1', num(5)), { revision: 3, outcome: 'accepted', sequence: 1 })
    ).toEqual({
      ok: false,
      fault: 'revision-mismatch',
    });
    const refused = open();
    expect(
      refused.replay(
        { kind: 'undo', baseRevision: 1 },
        { revision: 2, outcome: 'accepted', sequence: 1 }
      )
    ).toEqual({
      ok: false,
      fault: 'refused',
    });
    expect(refused.state).toBe('disposed');
  });
});

describe('content that the writer keeps', () => {
  test('calculation flags, unknown parts, extensions and the sheet selection survive an edit', () => {
    const ext =
      '<ext uri="{00000000-0000-0000-0000-000000000001}"><u:keep xmlns:u="urn:example">1</u:keep></ext>';
    const bytes = buildXlsx({
      calcPr: 'calcId="191029" calcMode="manual" fullCalcOnLoad="1"',
      extraParts: [['/custom/note.bin', '', new Uint8Array([7, 7, 7])]],
      sheets: [
        {
          name: 'S',
          rows: row(1, [c('A1', 1), c('B1', 2, { f: 'A1+1' })]),
          viewChildren: '<selection activeCell="C3" sqref="C3"/>',
          ext,
        },
      ],
    });
    const w = open(bytes);
    apply(w, edit(1, 'A1', num(5)));
    const saved = readZip(saveXlsx(snapshotState(w.view()!.snapshot!)!.pkg));
    if (!saved.ok) throw new Error('zip');
    const text = (name: string) => new TextDecoder().decode(saved.entries.get(name));
    const workbook = text('/xl/workbook.xml');
    expect(workbook).toContain('calcMode="manual"');
    expect(workbook).toContain('calcId="191029"');
    expect(workbook).toContain('fullCalcOnLoad="1"');
    const sheet = text('/xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<selection activeCell="C3" sqref="C3"/>');
    expect(sheet).toContain('u:keep');
    expect([...saved.entries.get('/custom/note.bin')!]).toEqual([7, 7, 7]);
  });

  test('a listener that throws is counted, and the writer goes on', () => {
    const w = open();
    w.subscribe(() => {
      throw new Error('listener');
    });
    apply(w, edit(1, 'A1', num(5)));
    expect(w.counters()).toMatchObject({ listenerErrors: 1, released: 1, committed: 1 });
    expect(w.state).toBe('ready');
  });
});

describe('checkpoint', () => {
  test('the image of the committed revision reopens with the same content and no history', () => {
    const w = open();
    apply(w, edit(1, 'A1', num(5)));
    const p = prepared(w, edit(2, 'A1', num(6)));
    // A prepared command is never in an image.
    expect(w.checkpoint()).toBeNull();
    w.commit(p.ticket, { sequence: (sequence += 1) });
    const image = w.checkpoint()!;
    expect(image.revision as number).toBe(3);
    const reopened = open(image.bytes, image.revision);
    expect([reopened.revision as number, a1(reopened), reopened.history().canUndo]).toEqual([
      3,
      { kind: 'number', value: 6 },
      false,
    ]);
    expect(w.counters().checkpoints).toBe(1);
  });

  test('replay after a checkpoint continues the logical revisions', () => {
    const w = open();
    apply(w, edit(1, 'A1', num(5)));
    const image = w.checkpoint()!;
    const next = edit(2, 'A1', num(8));
    const p = apply(w, next);
    const b = open(image.bytes, image.revision);
    expect(
      b.replay(next, { revision: p.revision, outcome: p.outcome, sequence: sequence })
    ).toMatchObject({ ok: true, revision: 3 });
    expect(a1(b)).toEqual({ kind: 'number', value: 8 });
  });
});
