// The persistent sheet index (change `workbook-action-performance`, task 2.2): an index derived
// from the changed rows of a typed edit (`row-delta.ts`) equals a full build of the same tree and
// a fresh read of the saved part, after each step of seeded edit sequences, in both read orders.
// Each refused derivation builds in full with its exact reason. The bounds hold after an insert,
// a removal and a shrink. A derived index copies only the tree path of each changed row, keeps no
// earlier revision alive, and the row tree and the column sets answer as a brute-force model.
// `x:sheetData` (`CT_SheetData`) and `x:row` (`CT_Row`): ECMA-376 Part 1, 18.3.1.80 and 18.3.1.73.

import { describe, expect, spyOn, test } from 'bun:test';
import { c, row, type FixtureWorkbook } from '../../../../../../scripts/fixtures/builder.ts';
import { xmlPartOf, type XlsxPackage } from '../../package/package.ts';
import { parseXmlPart, type Element, type Node, type XmlPart } from '../../package/tree.ts';
import { serializeXmlPart } from '../../package-write/serialize.ts';
import { NS } from '../../package/namespaces.ts';
import { child } from '../../package/query.ts';
import { columnLetters } from '../../cell-ref.ts';
import { workbookIndex } from '../workbook-index.ts';
import { WorkbookDocumentStore } from '../../store/document-store.ts';
import type { CellInput, WorkbookOp } from '../../store/ops.ts';
import { workProbeTestRecorder } from '../../work-probe.ts';
import { open } from '../../__tests__/structure-helpers.ts';
import {
  adoptRowDelta,
  cellKey,
  cellRowsBetween,
  hiddenRowsBetween,
  indexTree,
  missesResult,
  rowRecordOf,
  rowsBetween,
  sheetIndex,
  sheetIndexTestRecorder,
  valuedColumnsOf,
  type SheetIndex,
} from '../sheet-index.ts';
import { getRowDelta, recordRowDelta, rowDeltaOf, sheetDataOf } from '../row-delta.ts';
import {
  recordAfter,
  recordAt,
  recordBefore,
  rowRecord,
  treeOf,
  withRecord,
  type RowNode,
  type RowRecord,
} from '../row-trie.ts';
import {
  columnRows,
  setHas,
  setNext,
  setPrev,
  setSize,
  setWith,
  type RowSet,
} from '../column-sets.ts';

const SHEET = 'S';

/** A seeded generator (mulberry32): the same seed gives the same sequence on every machine. */
function random(seed: number): () => number {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

/** A workbook of `rows` rows with gaps, hidden rows and rows of height 0. */
function workbook(rows: number): FixtureWorkbook {
  let xml = '';
  for (let r = 1; r <= rows; r += 1) {
    if (r % 7 === 0) continue;
    const attrs = r % 11 === 0 ? 'hidden="1"' : r % 13 === 0 ? 'ht="0" customHeight="1"' : '';
    const cells = [c(`A${r}`, r), c(`C${r}`, r * 2)];
    if (r % 3 === 0) cells.push(c(`E${r}`, 'x', { t: 's' }));
    xml += row(r, cells, attrs);
  }
  return { sheets: [{ name: SHEET, rows: xml }], strings: ['x', 'y'] };
}

const partOf = (pkg: XlsxPackage): XmlPart =>
  xmlPartOf(pkg, workbookIndex(pkg)!.sheets.find((s) => s.name === SHEET)!.partName)!;

/** The same part with a new `x:sheetData` object: no cached core and no record, so a full build. */
function fullCopy(part: XmlPart): XmlPart {
  const sd = sheetDataOf(part)!;
  const copy: Element = { ...sd };
  return {
    ...part,
    root: { ...part.root, children: part.root.children.map((n) => (n === sd ? copy : n)) },
  };
}

/** The part read again from its own XML: new nodes, new ids. */
function reread(part: XmlPart): XmlPart {
  const r = parseXmlPart(part.partName, serializeXmlPart(part));
  if (!r.ok) throw new Error(r.reason);
  return r.part;
}

/** An element as text: names, attributes and children, with no node id. */
function text(n: Node): string {
  if (n.type === 'text') return JSON.stringify(n.value);
  const attrs = n.attrs.map((a) => `${a.local}=${a.value}`).join(' ');
  return `<${n.local} ${attrs}>${n.children.map(text).join('')}</${n.local}>`;
}

/** The answers of an index: by node identity, or by the text of each node. */
function shape(ix: SheetIndex, byText: boolean) {
  const node = (el: Element) => (byText ? text(el) : el);
  return {
    cells: [...ix.cells].map(([k, e]) => [k, e.row, e.col, node(e.el), node(e.rowEl)]),
    rows: [...ix.rows].map(([r, el]) => [r, node(el)]),
    order: [...ix.order],
    sizes: [ix.cells.size, ix.rows.size],
    formulas: ix.formulas,
    unresolved: indexTree(ix)?.tree?.unresolved,
    problems: ix.problems,
  };
}

/** Point lookups, `rowsBetween` and the column sets agree with the cells of `fresh`. */
function expectSameReads(ix: SheetIndex, fresh: SheetIndex, next: () => number) {
  for (let k = 0; k < 64; k += 1) {
    const r = Math.floor(next() * 90);
    const col = Math.floor(next() * 9);
    const key = r * 16_384 + col;
    expect(ix.cells.get(key)?.el ?? null).toBe(fresh.cells.get(key)?.el ?? null);
    expect(ix.cells.has(key)).toBe(fresh.cells.has(key));
    expect(ix.rows.get(r) ?? null).toBe(fresh.rows.get(r) ?? null);
  }
  const top = Math.floor(next() * 60);
  const bottom = top + Math.floor(next() * 30);
  const ranged = [...rowsBetween(ix, top, bottom)!].flatMap((r) => r.cells.map((e) => e.el));
  const expected = [...fresh.cells.values()].filter((e) => e.row >= top && e.row <= bottom);
  expect(ranged).toEqual(expected.map((e) => e.el));
  // The column sets: the valued rows of each column, from the cells.
  const sets = valuedColumnsOf(ix)!;
  for (let col = 0; col < 9; col += 1) {
    const want = [...fresh.cells.values()]
      .filter((e) => e.col === col && e.el.children.some((n) => n.type === 'element'))
      .map((e) => e.row);
    const got: number[] = [];
    const set = columnRows(sets, col);
    for (let v = setNext(set, 0); v !== undefined; v = setNext(set, v + 1)) got.push(v);
    expect({ col, got }).toEqual({ col, got: want });
    expect(setSize(set)).toBe(want.length);
  }
}

/** One random op of a sequence, on sheet `S`. */
function randomOps(next: () => number, step: number): readonly WorkbookOp[] | 'undo' | 'redo' {
  const ref = () => `${columnLetters(1 + Math.floor(next() * 8))}${1 + Math.floor(next() * 85)}`;
  const set = (value: CellInput): WorkbookOp => ({
    op: 'setCellValue',
    sheet: SHEET,
    ref: ref(),
    value,
  });
  const pick = next();
  if (pick < 0.25) return [set({ type: 'number', value: step })];
  if (pick < 0.4) return [set({ type: 'string', value: `t${step % 5}` })];
  if (pick < 0.5) return [set({ type: 'empty' })];
  if (pick < 0.58)
    return [
      set({ type: 'number', value: 1 }),
      set({ type: 'empty' }),
      set({ type: 'number', value: 2 }),
    ];
  if (pick < 0.64) {
    const top = 1 + Math.floor(next() * 80);
    return [{ op: 'clearValues', sheet: SHEET, ref: `A${top}:H${top + Math.floor(next() * 3)}` }];
  }
  if (pick < 0.7) return [{ op: 'applyFormat', sheet: SHEET, ref: ref(), patch: { bold: true } }];
  if (pick < 0.8) return 'undo';
  if (pick < 0.88) return 'redo';
  if (pick < 0.91)
    return [{ op: 'insertRows', sheet: SHEET, start: 5 + Math.floor(next() * 40), count: 1 }];
  if (pick < 0.94)
    return [{ op: 'deleteRows', sheet: SHEET, start: 5 + Math.floor(next() * 40), count: 1 }];
  // A refused op: the transaction changes nothing.
  return [{ op: 'setCellValue', sheet: SHEET, ref: 'A0', value: { type: 'number', value: 1 } }];
}

describe('a derived sheet index', () => {
  for (const seed of [1, 2, 3, 4]) {
    test(`equals a full build and a fresh read after each of 50 edits (seed ${seed})`, () => {
      const next = random(seed);
      const store = new WorkbookDocumentStore(open(workbook(80)));
      sheetIndex(partOf(store.package));
      const recorder = sheetIndexTestRecorder();
      recorder.reset();
      expect(sheetIndex(partOf(store.package)).problems).toEqual([]);
      let derived = 0;
      let accepted = 0;
      for (let step = 0; step < 50; step += 1) {
        const ops = randomOps(next, step);
        const probe = workProbeTestRecorder();
        probe.reset();
        const result =
          ops === 'undo' ? store.undo() : ops === 'redo' ? store.redo() : store.transact(ops);
        if (result.ok) accepted += 1;
        derived += probe.snapshot().sheetIndexDeltas;
        const part = partOf(store.package);
        // Both read orders: the incremental index first, or the full build first.
        const first = step % 2 === 0;
        const full = first ? sheetIndex(fullCopy(part)) : undefined;
        const ix = sheetIndex(part);
        const fresh = full ?? sheetIndex(fullCopy(part));
        expect(shape(ix, false)).toEqual(shape(fresh, false));
        expect(shape(ix, true)).toEqual(shape(sheetIndex(reread(part)), true));
        expectSameReads(ix, fresh, next);
      }
      // The sequence derived indexes, and no derivation refused for a wrong record.
      expect(accepted).toBeGreaterThan(25);
      expect(derived).toBeGreaterThan(10);
      const fallbacks = recorder.fallbacks;
      expect([fallbacks.mismatch, fallbacks['not-verified'], fallbacks.problems]).toEqual([
        0, 0, 0,
      ]);
    });
  }

  test('the index knows whether a formula cell has no stored result, through edits and undo', () => {
    // `D2` holds an `x:f` and an `x:v`. A formula edit stores an `x:f` only.
    const rows = row(1, [c('A1', 1)]) + row(2, [c('D2', 2, { f: 'A1*2' })]);
    const store = new WorkbookDocumentStore(open({ sheets: [{ name: SHEET, rows }] }));
    const misses = () => {
      const part = partOf(store.package);
      const answer = missesResult(sheetIndex(part));
      expect(answer).toBe(missesResult(sheetIndex(fullCopy(part))));
      return answer;
    };
    const set = (ref: string, value: CellInput) =>
      expect(store.transact([{ op: 'setCellValue', sheet: SHEET, ref, value }]).ok).toBe(true);
    expect(misses()).toBe(false);
    set('B40', { type: 'formula', text: 'A1+1' });
    expect(misses()).toBe(true);
    set('B40', { type: 'number', value: 3 });
    expect(misses()).toBe(false);
    expect(store.undo().ok).toBe(true);
    expect(misses()).toBe(true);
  });

  test('a row keeps its hidden flag and its missing result apart, through edits and undo', () => {
    // `x:row/@hidden` (`CT_Row`, 18.3.1.73) on rows 2 and 40, and an `x:f` with no `x:v` in row 40.
    const rows =
      row(1, [c('A1', 1)]) +
      row(2, [c('B2', 2)], 'hidden="1"') +
      row(40, [c('B40', 3)], 'hidden="true"');
    const store = new WorkbookDocumentStore(open({ sheets: [{ name: SHEET, rows }] }));
    const facts = () => {
      const part = partOf(store.package);
      const read = (sheet: SheetIndex) => [
        hiddenRowsBetween(sheet, 0, 1_048_575),
        hiddenRowsBetween(sheet, 2, 39),
        missesResult(sheet),
      ];
      const answer = read(sheetIndex(part));
      expect(answer).toEqual(read(sheetIndex(fullCopy(part))));
      return answer;
    };
    const set = (ref: string, value: CellInput) =>
      expect(store.transact([{ op: 'setCellValue', sheet: SHEET, ref, value }]).ok).toBe(true);
    expect(facts()).toEqual([2, 1, false]);
    set('C40', { type: 'formula', text: 'A1+1' });
    expect(facts()).toEqual([2, 1, true]);
    set('C2', { type: 'number', value: 4 });
    set('A3', { type: 'number', value: 5 });
    expect(facts()).toEqual([2, 1, true]);
    set('C40', { type: 'empty' });
    expect(facts()).toEqual([2, 1, false]);
    expect(store.undo().ok).toBe(true);
    expect(facts()).toEqual([2, 1, true]);
  });

  test('a commit indexes only its row, at any sheet size, and copies at most 4 nodes', () => {
    const commit = (rows: number) => {
      const store = new WorkbookDocumentStore(open(workbook(rows)));
      sheetIndex(partOf(store.package));
      const index = sheetIndexTestRecorder();
      const probe = workProbeTestRecorder();
      index.reset();
      probe.reset();
      const ok = store.transact([
        { op: 'setCellValue', sheet: SHEET, ref: 'C20', value: { type: 'number', value: 7 } },
      ]);
      expect(ok.ok).toBe(true);
      expect(sheetIndex(partOf(store.package)).cells.get(19 * 16_384 + 2)).toBeDefined();
      const w = probe.snapshot();
      return {
        builds: index.builds,
        cells: index.cells,
        deltas: w.sheetIndexDeltas,
        rows: w.sheetIndexRowsReindexed,
        nodes: w.sheetIndexNodesCopied,
        records: w.rowDeltaRecords,
        changes: w.rowDeltaChanges,
        slots: w.sheetIndexSlotsCopied,
      };
    };
    const [small, large] = [commit(80), commit(4000)];
    const { slots: s1, ...a } = small;
    const { slots: s2, ...b } = large;
    expect(a).toEqual({
      builds: 0,
      cells: 0,
      deltas: 1,
      rows: 1,
      nodes: 4,
      records: 1,
      changes: 1,
    });
    expect(b).toEqual(a);
    // The copied slots grow only with the occupied slots of the path: 4 nodes of 32 at most.
    // The measured slots of the two paths are pinned (task 2.4): a fuller node shows here.
    expect(s1).toBeLessThanOrEqual(128);
    expect(s2).toBeLessThanOrEqual(128);
    expect([s1, s2]).toEqual([37, 69]);
  });

  test('a removal and a shrink move the bounds back; an insert moves them out', () => {
    const store = new WorkbookDocumentStore(open(workbook(20)));
    sheetIndex(partOf(store.package));
    const tree = () => {
      const ix = sheetIndex(partOf(store.package));
      return rowRecordOf(ix, 0) && { rows: ix.rows.size, cells: ix.cells.size, ix };
    };
    const lastValue = () => {
      let last = -1;
      for (const e of sheetIndex(partOf(store.package)).cells.values())
        if (e.el.children.some((n) => n.type === 'element')) last = Math.max(last, e.row);
      return last;
    };
    const set = (ref: string, value: CellInput) =>
      expect(store.transact([{ op: 'setCellValue', sheet: SHEET, ref, value }]).ok).toBe(true);
    expect(lastValue()).toBe(19);
    set('H500', { type: 'number', value: 1 });
    expect(tree()!.ix.rows.has(499)).toBe(true);
    expect(lastValue()).toBe(499);
    // The cell was the only one of its row: the row goes, and the last row goes back.
    set('H500', { type: 'empty' });
    expect(tree()!.ix.rows.has(499)).toBe(false);
    expect(lastValue()).toBe(19);
    // Removing the cells of the last row shrinks the extent to the row before it.
    set('A20', { type: 'empty' });
    set('C20', { type: 'empty' });
    expect(lastValue()).toBe(18);
    // The same answers as a full build after each step.
    const part = partOf(store.package);
    expect(shape(sheetIndex(part), false)).toEqual(shape(sheetIndex(fullCopy(part)), false));
  });
});

/** A worksheet part of rows given as XML, with every `x:row` direct in `x:sheetData`. */
function part(rows: string, name = '/xl/worksheets/sheet9.xml'): XmlPart {
  const r = parseXmlPart(
    name,
    `<worksheet xmlns="${NS.x}"><sheetData>${rows}</sheetData></worksheet>`
  );
  if (!r.ok) throw new Error(r.reason);
  return r.part;
}

/** `prev` with child `at` of its `x:sheetData` replaced by `node` (or removed by null). */
function edited(prev: XmlPart, at: number, node: Element | null, insert = false): XmlPart {
  const sd = sheetDataOf(prev)!;
  const kids = sd.children.slice();
  if (insert) kids.splice(at, 0, node!);
  else if (node) kids[at] = node;
  else kids.splice(at, 1);
  const next: Element = { ...sd, children: kids };
  return {
    ...prev,
    root: { ...prev.root, children: prev.root.children.map((n) => (n === sd ? next : n)) },
  };
}

const rowEl = (xml: string): Element => {
  const r = parseXmlPart(
    '/x.xml',
    `<worksheet xmlns="${NS.x}"><sheetData>${xml}</sheetData></worksheet>`
  );
  if (!r.ok) throw new Error(r.reason);
  return child(r.part.root, 'x:sheetData')!.children[0] as Element;
};

/** Records `edits` from `prev` to `next`, derives, and returns the reason of the full build. */
function reasonOf(prev: XmlPart, next: XmlPart, edits: Parameters<typeof recordRowDelta>[3]) {
  sheetIndex(prev);
  recordRowDelta(prev, sheetDataOf(prev)!, sheetDataOf(next)!, edits);
  adoptRowDelta(sheetDataOf(next)!);
  const recorder = sheetIndexTestRecorder();
  recorder.reset();
  const ix = sheetIndex(next);
  const builds = recorder.builds;
  const reasons = Object.entries(recorder.fallbacks)
    .filter(([, n]) => n > 0)
    .map(([r]) => r);
  // Whatever the reason, the answer is the one of a full build.
  expect(shape(ix, false)).toEqual(shape(sheetIndex(fullCopy(next)), false));
  return { builds, reasons, ix };
}

const THREE =
  '<row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><v>3</v></c></row>';

describe('a refused derivation builds in full, with its reason', () => {
  test('a correct record derives, and its delta is verified', () => {
    const prev = part(THREE);
    const after = rowEl('<row r="2"><c r="B2"><v>9</v></c></row>');
    const next = edited(prev, 1, after);
    const before = sheetDataOf(prev)!.children[1] as Element;
    const r = reasonOf(prev, next, [{ row: 2, before, after, beforeAt: 1, afterAt: 1 }]);
    expect(r).toMatchObject({ builds: 0, reasons: [] });
    const delta = getRowDelta(next)!;
    expect(delta.previous).toBe(prev);
    expect(delta.changes).toEqual([{ row: 2, before, after, beforeAt: 1, afterAt: 1 }]);
  });

  test('a changed row with a problem: problems', () => {
    const prev = part(THREE);
    const after = rowEl('<row r="2"><c r="B3"><v>9</v></c></row>');
    const next = edited(prev, 1, after);
    const before = sheetDataOf(prev)!.children[1] as Element;
    const r = reasonOf(prev, next, [{ row: 2, before, after, beforeAt: 1, afterAt: 1 }]);
    expect(r).toMatchObject({ builds: 1, reasons: ['problems'] });
    expect(r.ix.problems).toEqual([{ code: 'cell-in-wrong-row', at: 'B3' }]);
  });

  test('a changed row whose number is not the row of the record: mismatch', () => {
    const prev = part(THREE);
    const sd = sheetDataOf(prev)!;
    // The places hold, so the record is verified, but the new element is row 5, not row 2.
    const moved = rowEl('<row r="5"><c r="A5"><v>9</v></c></row>');
    const next = edited(prev, 1, moved);
    const r = reasonOf(prev, next, [
      { row: 2, before: sd.children[1] as Element, after: moved, beforeAt: 1, afterAt: 1 },
    ]);
    expect(r).toMatchObject({ builds: 1, reasons: ['mismatch'] });
  });

  test('a row placed out of order: mismatch', () => {
    const prev = part(THREE);
    const added = rowEl('<row r="9"><c r="A9"><v>9</v></c></row>');
    // Row 9 inserted before row 2: the places are right, the order is not.
    const next = edited(prev, 1, added, true);
    const r = reasonOf(prev, next, [{ row: 9, before: null, after: added, afterAt: 1 }]);
    expect(r).toMatchObject({ builds: 1, reasons: ['mismatch'] });
    expect(r.ix.problems.length).toBeGreaterThan(0);
  });

  test('a record whose places do not match: not-verified', () => {
    const prev = part(THREE);
    const after = rowEl('<row r="2"><c r="B2"><v>9</v></c></row>');
    const next = edited(prev, 1, after);
    const before = sheetDataOf(prev)!.children[1] as Element;
    const r = reasonOf(prev, next, [{ row: 2, before, after, beforeAt: 0, afterAt: 1 }]);
    expect(r).toMatchObject({ builds: 1, reasons: ['not-verified'] });
    expect(rowDeltaOf(next)).toEqual({ miss: 'not-verified' });
  });

  test('a removed row before a row without @r: unpinned-row', () => {
    const prev = part(
      '<row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row><row><c><v>3</v></c></row>'
    );
    const next = edited(prev, 1, null);
    const before = sheetDataOf(prev)!.children[1] as Element;
    const r = reasonOf(prev, next, [{ row: 2, before, after: null, beforeAt: 1 }]);
    expect(r).toMatchObject({ builds: 1, reasons: ['unpinned-row'] });
    // The full build numbers the last row 2.
    expect([...r.ix.rows.keys()]).toEqual([0, 1]);
  });

  test('no previous index: no-previous-index; no record: no-record', () => {
    const prev = part(THREE, '/xl/worksheets/sheet8.xml');
    const after = rowEl('<row r="2"><c r="B2"><v>9</v></c></row>');
    const next = edited(prev, 1, after);
    const before = sheetDataOf(prev)!.children[1] as Element;
    recordRowDelta(prev, sheetDataOf(prev)!, sheetDataOf(next)!, [
      { row: 2, before, after, beforeAt: 1, afterAt: 1 },
    ]);
    const recorder = sheetIndexTestRecorder();
    recorder.reset();
    sheetIndex(next);
    expect(recorder.fallbacks['no-previous-index']).toBe(1);
    expect(rowDeltaOf(part(THREE))).toEqual({ miss: 'no-record' });
  });

  test('a released previous revision: released', async () => {
    const make = () => {
      const prev = part(THREE, '/xl/worksheets/sheet7.xml');
      const after = rowEl('<row r="2"><c r="B2"><v>9</v></c></row>');
      const next = edited(prev, 1, after);
      recordRowDelta(prev, sheetDataOf(prev)!, sheetDataOf(next)!, [
        {
          row: 2,
          before: sheetDataOf(prev)!.children[1] as Element,
          after,
          beforeAt: 1,
          afterAt: 1,
        },
      ]);
      return { next, ref: new WeakRef(prev) };
    };
    const { next, ref } = make();
    for (let i = 0; i < 10 && ref.deref(); i += 1) {
      await new Promise((r) => setTimeout(r, 0));
      Bun.gc(true);
    }
    // The record holds the previous part only weakly.
    expect(ref.deref()).toBeUndefined();
    expect(rowDeltaOf(next)).toEqual({ miss: 'released' });
  });
});

describe('memory', () => {
  test('a chain of derived indexes keeps no earlier revision alive', async () => {
    const store = new WorkbookDocumentStore(open(workbook(200)));
    sheetIndex(partOf(store.package));
    const refs: WeakRef<object>[] = [];
    const edit = (i: number) => {
      refs.push(new WeakRef(partOf(store.package)));
      store.transact([
        {
          op: 'setCellValue',
          sheet: SHEET,
          ref: `C${10 + (i % 50)}`,
          value: { type: 'number', value: i },
        },
      ]);
      sheetIndex(partOf(store.package));
    };
    for (let i = 0; i < 40; i += 1) edit(i);
    const last = sheetIndex(partOf(store.package));
    for (let i = 0; i < 10 && refs.some((r) => r.deref()); i += 1) {
      await new Promise((r) => setTimeout(r, 0));
      Bun.gc(true);
    }
    expect(refs.filter((r) => r.deref()).length).toBe(0);
    // The newest index still answers in full.
    expect(last.cells.size).toBe(sheetIndex(fullCopy(partOf(store.package))).cells.size);
  });
});

describe('the row tree and the column sets', () => {
  const rec = (r: number): RowRecord => rowRecord(r, rowEl(`<row r="${r + 1}"/>`), [], 0, true);

  test('lookups, neighbours and summaries match a model after random inserts and removals', () => {
    const next = random(9);
    const model = new Set<number>();
    let tree: RowNode | undefined = treeOf([]);
    const span = [31, 32, 1023, 1024, 32_767, 32_768, 1_048_575, 0];
    for (let i = 0; i < 2000; i += 1) {
      const r = i < span.length ? span[i]! : Math.floor(next() * (next() < 0.5 ? 3000 : 1_048_576));
      if (model.has(r) && next() < 0.5) {
        model.delete(r);
        tree = withRecord(tree, r, undefined);
      } else {
        model.add(r);
        tree = withRecord(tree, r, rec(r));
      }
    }
    const sorted = [...model].sort((a, b) => a - b);
    expect(tree?.rows ?? 0).toBe(sorted.length);
    expect(treeOf(sorted.map(rec))?.rows).toBe(sorted.length);
    for (let i = 0; i < 500; i += 1) {
      const r = Math.floor(next() * 1_048_576);
      expect(recordAt(tree, r) !== undefined).toBe(model.has(r));
      const below = sorted.filter((x) => x < r).at(-1);
      const above = sorted.find((x) => x > r);
      expect(recordBefore(tree, r)?.row).toBe(below);
      expect(recordAfter(tree, r)?.row).toBe(above);
    }
    expect(recordAfter(tree, -1)?.row).toBe(sorted[0]);
  });

  test('a set of rows answers has, next and previous as a model, bit 31 included', () => {
    const next = random(11);
    const model = new Set<number>();
    let set: RowSet;
    const edges = [0, 31, 32, 63, 1023, 1024, 32_767, 32_768, 1_048_575];
    for (let i = 0; i < 3000; i += 1) {
      const r =
        i < edges.length ? edges[i]! : Math.floor(next() * (next() < 0.7 ? 4096 : 1_048_576));
      const on = !(model.has(r) && next() < 0.4);
      if (on) model.add(r);
      else model.delete(r);
      set = setWith(set, r, on);
    }
    const sorted = [...model].sort((a, b) => a - b);
    expect(setSize(set)).toBe(sorted.length);
    for (let i = 0; i < 1000; i += 1) {
      const r = i < edges.length ? edges[i]! : Math.floor(next() * 1_048_576);
      expect(setHas(set, r)).toBe(model.has(r));
      expect(setNext(set, r)).toBe(sorted.find((x) => x >= r));
      expect(setPrev(set, r)).toBe(sorted.filter((x) => x <= r).at(-1));
    }
    // A fractional row, a row past the bounds and a value that is not a number answer as the
    // model: 1048575.5 rounds up past the last row, so nothing follows it.
    const odd = [NaN, Infinity, -Infinity, 1_048_576, 1_048_577];
    for (const e of edges) for (const d of [-1, -0.5, 0.5, 1]) odd.push(e + d);
    for (const r of odd) {
      expect({ r, next: setNext(set, r) }).toEqual({ r, next: sorted.find((x) => x >= r) });
      expect({ r, prev: setPrev(set, r) }).toEqual({
        r,
        prev: sorted.filter((x) => x <= r).at(-1),
      });
    }
    // Removing every row leaves the empty set.
    for (const r of sorted) set = setWith(set, r, false);
    expect(set).toBeUndefined();
  });
});

describe('the index object', () => {
  /** A worksheet part with one row of `n` cells, in column order or reversed. */
  const oneRow = (n: number, reversed: boolean, extra: string[] = []): XmlPart => {
    const refs = Array.from({ length: n }, (_, i) => columnLetters(reversed ? n - i : i + 1));
    const cells = [...refs, ...extra].map((col, i) => c(`${col}1`, i + 10));
    const pkg = open({ sheets: [{ name: SHEET, rows: row(1, cells) }] });
    return xmlPartOf(pkg, workbookIndex(pkg)!.sheets[0]!.partName)!;
  };

  test('a row out of order costs one column lookup for each cell, and keeps every problem', () => {
    for (const n of [32, 64, 128]) {
      const part = oneRow(n, true, ['A']);
      const has = spyOn(Set.prototype, 'has');
      let index: SheetIndex;
      let lookups: number;
      try {
        index = sheetIndex({ ...part });
        lookups = has.mock.calls.length;
      } finally {
        has.mockRestore();
      }
      // One lookup for each cell after the first: the reversed cells and the repeated `A`.
      expect({ n, lookups }).toEqual({ n, lookups: n });
      expect(index.cells.size).toBe(n);
      expect(index.problems.filter((p) => p.code === 'cell-out-of-order')).toHaveLength(n - 1);
      expect(index.problems.at(-1)).toEqual({ code: 'duplicate-cell', at: 'A1' });
    }
    // A row in order makes no lookup.
    const inOrder = oneRow(128, false);
    const has = spyOn(Set.prototype, 'has');
    let lookups: number;
    try {
      expect(sheetIndex({ ...inOrder }).problems).toEqual([]);
      lookups = has.mock.calls.length;
    } finally {
      has.mockRestore();
    }
    expect(lookups).toBe(0);
  });

  test('cells and rows call back with thisArg, as a Map does', () => {
    const index = sheetIndex({ ...oneRow(8, false) });
    const ctx = { calls: 0 };
    const seen: unknown[] = [];
    index.cells.forEach(function (this: unknown, _v, key, map) {
      seen.push(this, map === index.cells, typeof key);
      ctx.calls += 1;
    }, ctx);
    index.rows.forEach(function (this: unknown, _v, key, map) {
      seen.push(this, map === index.rows, typeof key);
      ctx.calls += 1;
    }, ctx);
    expect(ctx.calls).toBe(9);
    expect(seen).toEqual(Array.from({ length: 9 }, () => [ctx, true, 'number']).flat());
  });

  test('the maps keep their tree private, so a serializer writes no row', () => {
    const index = sheetIndex({ ...oneRow(64, false) });
    expect(Object.keys(index.cells)).toEqual([]);
    expect(Object.keys(index.rows)).toEqual([]);
    expect(JSON.stringify(index.cells)).toBe('{}');
    expect(JSON.stringify(index.rows)).toBe('{}');
    expect(JSON.stringify({ ...index.cells, ...index.rows })).toBe('{}');
  });

  test('a walk of the rows with cells skips each row that holds no cell', () => {
    for (const n of [4, 16, 64]) {
      const empty = Array.from(
        { length: n },
        (_, i) => `<row r="${i + 2}" customHeight="1" ht="12"/>`
      ).join('');
      const pkg = open({ sheets: [{ name: SHEET, rows: row(1, [c('A1', 1.25)]) + empty }] });
      const index = sheetIndex(xmlPartOf(pkg, workbookIndex(pkg)!.sheets[0]!.partName)!);
      expect([...cellRowsBetween(index, 0, 1_048_575)!].map((r) => r.row)).toEqual([0]);
      // The general walk still gives every row, for a reader that rewrites empty rows too.
      expect([...rowsBetween(index, 0, 1_048_575)!]).toHaveLength(n + 1);
      // Any other index object has no row tree.
      expect(cellRowsBetween({ ...index }, 0, 10)).toBeUndefined();
    }
  });

  test('a spread copy holds the order, and the order is made once for each core', () => {
    const part = oneRow(8, false);
    const index = sheetIndex({ ...part });
    expect(Object.keys(index)).toContain('order');
    const probe = workProbeTestRecorder();
    probe.reset();
    const copy = { ...index };
    expect(copy.order).toEqual(index.order);
    expect(copy.order).toBe(index.order);
    expect(copy.order).toHaveLength(8);
    expect(probe.snapshot().sheetIndexOrderCopies).toBe(1);
    // A second index of the same `x:sheetData` shares the core and its order.
    expect(sheetIndex({ ...part }).order).toBe(index.order);
    expect(probe.snapshot().sheetIndexOrderCopies).toBe(1);
  });

  test('a shipped build keeps no test-only state of the index', async () => {
    const build = async (shipping: boolean) => {
      const r = await Bun.build({
        entrypoints: [`${import.meta.dir}/../sheet-index.ts`],
        target: 'browser',
        format: 'esm',
        minify: { syntax: true, whitespace: false, identifiers: false },
        define: shipping ? { __XLSX_SHIPPING__: 'true' } : {},
      });
      if (!r.success) throw new Error('the build failed');
      return (await Promise.all(r.outputs.map((o) => o.text()))).join('\n');
    };
    const [shipped, development] = [await build(true), await build(false)];
    // Each count that only the work probe reads: of the index, and of its column sets.
    const counted = (name: string) =>
      new RegExp(`\\b${name}\\s*(\\+=|\\+\\+)|\\+\\+\\s*${name}\\b`);
    const updates = [
      /rebuilds\.set\(/,
      counted('sheetIndexBuilds'),
      counted('sheetIndexCells'),
      counted('cellTotal'),
      counted('reindexed'),
      counted('visits'),
      counted('updates'),
    ];
    for (const pattern of updates) {
      expect({ pattern: String(pattern), shipped: pattern.test(shipped) }).toEqual({
        pattern: String(pattern),
        shipped: false,
      });
      expect({ pattern: String(pattern), development: pattern.test(development) }).toEqual({
        pattern: String(pattern),
        development: true,
      });
    }
  }, 60_000);
});

describe('a walk of the cells', () => {
  /**
   * Each row record that an array iterator hands to a walk while it holds no cell (or, for
   * `valued`, no valued cell). A walk reads the summary of each child of a node on its path, so
   * a skipped row next to a row with cells is still seen once; a walk that descends into empty
   * rows sees each of them.
   */
  const emptyRowsSeen = <R>(
    need: 'cellCount' | 'valued',
    run: () => R
  ): { seen: number; answer: R } => {
    const iterator = Object.getPrototypeOf([][Symbol.iterator]()) as {
      next: (this: Iterator<unknown>) => IteratorResult<unknown>;
    };
    const next = iterator.next;
    let seen = 0;
    iterator.next = function (this: Iterator<unknown>) {
      const result = next.call(this);
      const v = result.value as { leaf?: boolean; cellCount?: number; valued?: number } | undefined;
      if (v && typeof v === 'object' && v.leaf === true && v[need] === 0) seen += 1;
      return result;
    };
    try {
      return { answer: run(), seen };
    } finally {
      iterator.next = next;
    }
  };

  /**
   * A sheet with a valued cell in row 1 and in row `n` + 2, and `n` rows between them that hold
   * no cell (`kept: 'rows'`) or only a cell with no value (`kept: 'cells'`).
   */
  const book = (n: number, kept: 'rows' | 'cells'): SheetIndex => {
    let rows = row(1, [c('A1', 1.25)]);
    for (let j = 2; j <= n + 1; j += 1)
      rows +=
        kept === 'rows'
          ? `<row r="${j}" customHeight="1" ht="12"/>`
          : `<row r="${j}"><c r="B${j}" s="0"/></row>`;
    rows += row(n + 2, [c(`A${n + 2}`, 2.5)]);
    const pkg = open({ sheets: [{ name: SHEET, rows }] });
    return sheetIndex(xmlPartOf(pkg, workbookIndex(pkg)!.sheets[0]!.partName)!);
  };

  test('the cell walks skip the rows with no cell, and the row walks keep them', () => {
    for (const n of [64, 257, 1024]) {
      const index = book(n, 'rows');
      const cells = [cellKey(0, 0), cellKey(n + 1, 0)];
      const walks = {
        keys: () => [...index.cells.keys()],
        values: () => [...index.cells.values()].map((e) => cellKey(e.row, e.col)),
        entries: () => [...index.cells.entries()].map(([k]) => k),
        forEach: () => {
          const out: number[] = [];
          index.cells.forEach((_, k) => out.push(k));
          return out;
        },
        order: () => [...index.order],
      };
      for (const [name, walk] of Object.entries(walks)) {
        const { seen, answer } = emptyRowsSeen('cellCount', walk);
        expect({ n, name, answer }).toEqual({ n, name, answer: cells });
        // At most the 31 other rows of the leaf node of each row with cells: never `n`.
        expect({ n, name, few: seen <= 62 }).toEqual({ n, name, few: true });
      }
      // The rows keep every row element, with or without cells.
      expect([...index.rows.keys()]).toHaveLength(n + 2);
      let rows = 0;
      index.rows.forEach(() => (rows += 1));
      expect(rows).toBe(n + 2);
    }
  });

  test('the first column sets skip the rows with no valued cell', () => {
    for (const n of [64, 257, 1024]) {
      for (const kept of ['rows', 'cells'] as const) {
        const index = book(n, kept);
        const { seen, answer } = emptyRowsSeen('valued', () => valuedColumnsOf(index));
        expect(answer).toBeDefined();
        expect({ n, kept, few: seen <= 62 }).toEqual({ n, kept, few: true });
      }
    }
  });
});
