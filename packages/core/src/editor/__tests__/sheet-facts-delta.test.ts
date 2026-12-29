// The sheet facts, the hidden lines and the data edge over a derived sheet index (change
// `workbook-action-performance`, task 2.2). After each step of seeded edit sequences, the answers
// over the index of the store equal the answers over a copy of a full build: a copy is not an
// index that `sheetIndex` made, so it takes the paths that read every cell (`sheetFacts`) and the
// row geometry (`hiddenLines`), the independent model. Hidden rows are `x:row/@hidden` and
// `@ht` (`CT_Row`, ECMA-376 Part 1, 18.3.1.73), a custom default row height of 0
// (`x:sheetFormatPr`, 18.3.1.81), and hidden columns (`x:cols`, 18.3.1.17). The window layout of
// the store equals the layout of the saved bytes read again.

import { beforeAll, describe, expect, test } from 'bun:test';
import {
  buildXlsx,
  c,
  row,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, xmlPartOf, type XlsxPackage } from '../../store/package/package.ts';
import { saveXlsx } from '../../store/package-write/save.ts';
import { columnLetters, MAX_COLS, MAX_ROWS } from '../../store/cell-ref.ts';
import { workbookIndex } from '../../store/workbook/workbook-index.ts';
import { WorkbookDocumentStore } from '../../store/store/document-store.ts';
import type { WorkbookOp } from '../../store/store/ops.ts';
import { sheetIndex, type SheetIndex } from '../../store/workbook/sheet-index.ts';
import type { XmlPart } from '../../store/package/tree.ts';
import { workProbeTestRecorder } from '../../store/work-probe.ts';
import {
  dataEdge,
  hiddenLines,
  sheetFacts,
  type HiddenLines,
  type SheetFacts,
} from '../sheet-facts.ts';
import type { GridPoint } from '../../contracts/index.ts';
import { layoutSheet } from '../../layout/sheet-layout.ts';
import { PRINT_PROFILE } from '../../layout/metrics.ts';
import type { TextMeasurer } from '../../layout/text/measurer.ts';
import { substituteMeasurer } from '../../layout/__tests__/test-fonts.ts';

const SHEET = 'S';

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

function workbook(zeroDefault: boolean): FixtureWorkbook {
  let xml = '';
  for (let r = 1; r <= 60; r += 1) {
    if (r % 7 === 0) continue;
    const attrs =
      r % 11 === 0
        ? 'hidden="1"'
        : r % 13 === 0
          ? 'ht="0.5" customHeight="1"'
          : zeroDefault && r % 2 === 0
            ? 'ht="18" customHeight="1"'
            : '';
    const cells = [c(`A${r}`, r), c(`C${r}`, r * 2)];
    // A formatted blank cell: indexed, with no value.
    if (r % 5 === 0) cells.push(`<c r="D${r}" s="0"/>`);
    if (r % 3 === 0) cells.push(c(`E${r}`, 'x', { t: 's' }));
    xml += row(r, cells, attrs);
  }
  return {
    sheets: [
      {
        name: SHEET,
        rows: xml,
        cols: '<cols><col min="2" max="2" width="0" customWidth="1"/><col min="6" max="7" hidden="1" width="9"/></cols>',
        ...(zeroDefault ? { formatPr: 'defaultRowHeight="0" customHeight="1"' } : {}),
      },
    ],
    strings: ['x'],
  };
}

function open(wb: FixtureWorkbook | Uint8Array): XlsxPackage {
  const r = readXlsx(wb instanceof Uint8Array ? wb : buildXlsx(wb));
  if (!r.ok) throw new Error('read');
  return r.pkg;
}

const partOf = (pkg: XlsxPackage): XmlPart =>
  xmlPartOf(pkg, workbookIndex(pkg)!.sheets.find((s) => s.name === SHEET)!.partName)!;

/** The valued rows of a column, or columns of a row, through `next`. */
function members(line: ReturnType<SheetFacts['column']>): number[] {
  const out: number[] = [];
  for (let v = line.next(0); v !== undefined; v = line.next(v + 1)) out.push(v);
  return out;
}

/**
 * The data edge of the list-based implementation that this change replaced (the model): the
 * valued positions of the line, with each hidden one filtered out, and binary searches.
 */
function modelEdge(
  all: Int32Array,
  at: GridPoint,
  dRow: number,
  dCol: number,
  lines: HiddenLines
): GridPoint {
  const lowerBound = (list: Int32Array, v: number) => {
    let lo = 0;
    let hi = list.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (list[mid]! < v) lo = mid + 1;
      else hi = mid;
    }
    return lo;
  };
  const vertical = dRow !== 0;
  const hidden = vertical ? lines.row : lines.col;
  const min = (vertical ? lines.firstRow : lines.firstCol) ?? 0;
  const line = all.filter((v) => !hidden(v));
  const pos = vertical ? at.row : at.col;
  const max = (vertical ? MAX_ROWS : MAX_COLS) - 1;
  const dir = (vertical ? dRow : dCol) > 0 ? 1 : -1;
  const set = (v: number): GridPoint =>
    vertical ? { row: v, col: at.col } : { row: at.row, col: v };
  const shown = (v: number, d: 1 | -1): number | undefined => {
    if (d > 0) v = Math.max(v, min);
    for (; v >= min && v <= max; v += d) {
      if (!hidden(v)) return v;
      // The lines from 100 on have no record, so they are alike: one step passes them.
      if (v > 100) v = d > 0 ? max : 100;
    }
    return undefined;
  };
  const has = (v: number): boolean => {
    const i = lowerBound(line, v);
    return i < line.length && line[i] === v;
  };
  const edge = () => set(shown(dir > 0 ? max : min, dir > 0 ? -1 : 1) ?? pos);
  const next = shown(pos + dir, dir as 1 | -1);
  if (next === undefined) return set(pos);
  if (line.length === 0) return edge();
  if (has(pos) && has(next)) {
    let cur = next;
    for (let k = 0; k < line.length; k += 1) {
      const after = shown(cur + dir, dir as 1 | -1);
      if (after === undefined || !has(after)) break;
      cur = after;
    }
    return set(cur);
  }
  const i = lowerBound(line, dir > 0 ? next : next + 1);
  if (dir > 0) return i < line.length ? set(line[i]!) : edge();
  return i - 1 >= 0 ? set(line[i - 1]!) : edge();
}

/** The facts, hidden lines and data edges of `ix` equal those of a copy of it. */
function expectSameFacts(ix: SheetIndex, next: () => number) {
  const model = { ...ix } as SheetIndex;
  const [a, b] = [sheetFacts(ix), sheetFacts(model)];
  expect([a.lastRow, a.lastCol]).toEqual([b.lastRow, b.lastCol]);
  for (let col = 0; col < 9; col += 1)
    expect(members(a.column(col))).toEqual(members(b.column(col)));
  for (let r = 0; r < 90; r += 1) expect(members(a.row(r))).toEqual(members(b.row(r)));
  const [ha, hb] = [hiddenLines(ix), hiddenLines(model)];
  for (let r = -1; r < 100; r += 1) expect({ r, h: ha.row(r) }).toEqual({ r, h: hb.row(r) });
  for (const r of [MAX_ROWS - 1, MAX_ROWS]) expect(ha.row(r)).toBe(hb.row(r));
  for (let col = -1; col < 12; col += 1)
    expect({ col, h: ha.col(col) }).toEqual({ col, h: hb.col(col) });
  expect(ha.col(MAX_COLS - 1)).toBe(hb.col(MAX_COLS - 1));
  for (let k = 0; k < 80; k += 1) {
    const at = { row: Math.floor(next() * 80), col: Math.floor(next() * 9) };
    const [dRow, dCol] = [
      [1, 0],
      [-1, 0],
      [0, 1],
      [0, -1],
    ][Math.floor(next() * 4)]!;
    const list = Int32Array.from(members(dRow !== 0 ? b.column(at.col) : b.row(at.row)));
    expect({ at, dRow, dCol, edge: dataEdge(a, at, dRow!, dCol!, ha) }).toEqual({
      at,
      dRow,
      dCol,
      edge: modelEdge(list, at, dRow!, dCol!, hb),
    });
  }
}

function randomOps(next: () => number, step: number): readonly WorkbookOp[] | 'undo' | 'redo' {
  const ref = () => `${columnLetters(1 + Math.floor(next() * 8))}${1 + Math.floor(next() * 85)}`;
  const set = (value: (WorkbookOp & { op: 'setCellValue' })['value']): WorkbookOp => ({
    op: 'setCellValue',
    sheet: SHEET,
    ref: ref(),
    value,
  });
  const pick = next();
  if (pick < 0.3) return [set({ type: 'number', value: step })];
  if (pick < 0.45) return [set({ type: 'string', value: `t${step % 4}` })];
  if (pick < 0.6) return [set({ type: 'empty' })];
  if (pick < 0.68) {
    const top = 1 + Math.floor(next() * 80);
    return [{ op: 'clearValues', sheet: SHEET, ref: `A${top}:H${top + 2}` }];
  }
  if (pick < 0.74) return [{ op: 'applyFormat', sheet: SHEET, ref: ref(), patch: { bold: true } }];
  if (pick < 0.84) return 'undo';
  if (pick < 0.94) return 'redo';
  return [{ op: 'insertRows', sheet: SHEET, start: 5 + Math.floor(next() * 40), count: 1 }];
}

describe('facts over a derived sheet index', () => {
  for (const [seed, zeroDefault] of [
    [1, false],
    [2, true],
    [3, false],
  ] as const)
    test(`equal the model after each of 40 edits (seed ${seed})`, () => {
      const next = random(seed);
      const store = new WorkbookDocumentStore(open(workbook(zeroDefault)));
      expect(sheetIndex(partOf(store.package)).problems).toEqual([]);
      expectSameFacts(sheetIndex(partOf(store.package)), next);
      let accepted = 0;
      for (let step = 0; step < 40; step += 1) {
        const ops = randomOps(next, step);
        const r =
          ops === 'undo' ? store.undo() : ops === 'redo' ? store.redo() : store.transact(ops);
        if (r.ok) accepted += 1;
        expectSameFacts(sheetIndex(partOf(store.package)), next);
      }
      expect(accepted).toBeGreaterThan(20);
    });

  test('a commit updates the facts by its row: no cell, row or column read', () => {
    const store = new WorkbookDocumentStore(open(workbook(false)));
    const before = sheetIndex(partOf(store.package));
    sheetFacts(before);
    hiddenLines(before).row(69);
    const probe = workProbeTestRecorder();
    probe.reset();
    const ok = store.transact([
      { op: 'setCellValue', sheet: SHEET, ref: 'H70', value: { type: 'number', value: 1 } },
    ]);
    expect(ok).toMatchObject({ ok: true });
    const ix = sheetIndex(partOf(store.package));
    const facts = sheetFacts(ix);
    // The lines for the keys are built at the first lookup.
    expect(hiddenLines(ix).row(69)).toBe(false);
    expect([facts.lastRow, facts.lastCol]).toEqual([69, 7]);
    const w = probe.snapshot();
    expect({
      factsBuilds: w.sheetFactsBuilds,
      factsVisits: w.sheetFactsVisits,
      hiddenBuilds: w.hiddenLinesBuilds,
      hiddenRows: w.hiddenLinesRows,
      hiddenCols: w.hiddenLinesCols,
      columnBuilds: w.columnSetBuilds,
      columnUpdates: w.columnSetUpdates,
      columnCells: w.columnSetCells,
    }).toEqual({
      factsBuilds: 1,
      factsVisits: 0,
      hiddenBuilds: 1,
      hiddenRows: 0,
      hiddenCols: 0,
      columnBuilds: 0,
      columnUpdates: 1,
      columnCells: 1,
    });
  });
});

describe('the window layout over a derived sheet index', () => {
  let measurer: TextMeasurer;
  beforeAll(async () => {
    measurer = await substituteMeasurer();
  });
  const texts = (pkg: XlsxPackage) =>
    layoutSheet(
      pkg,
      SHEET,
      { width: 900, height: 700, scrollX: 0, scrollY: 0 },
      {
        measurer,
        profile: PRINT_PROFILE,
      }
    )!
      .panes.flatMap((p) => p.texts)
      .map((t) => [t.row, t.col, JSON.stringify(t.text.lines)]);

  test('equals the layout of the saved bytes after each of 20 edits', () => {
    const next = random(5);
    const store = new WorkbookDocumentStore(open(workbook(false)));
    let accepted = 0;
    for (let step = 0; step < 20; step += 1) {
      const ops = randomOps(next, step);
      const r = ops === 'undo' ? store.undo() : ops === 'redo' ? store.redo() : store.transact(ops);
      if (r.ok) accepted += 1;
      expect(texts(store.package)).toEqual(texts(open(saveXlsx(store.package))));
    }
    expect(accepted).toBeGreaterThan(10);
  });
});

test('a jump along rows that show searches the row tree for no row', () => {
  const N = 3000;
  const rows = Array.from({ length: N }, (_, i) => row(i + 1, [c(`A${i + 1}`, i)])).join('');
  const ix = sheetIndex(partOf(open({ sheets: [{ name: SHEET, rows }] })));
  const lines = hiddenLines(ix);
  let searches = 0;
  const counted: HiddenLines = {
    row: lines.row,
    col: lines.col,
    next: (...a) => ((searches += 1), lines.next(...a)),
  };
  const facts = sheetFacts(ix);
  expect(dataEdge(facts, { row: 0, col: 0 }, 1, 0, counted)).toEqual({ row: N - 1, col: 0 });
  expect(dataEdge(facts, { row: N - 1, col: 0 }, -1, 0, counted)).toEqual({ row: 0, col: 0 });
  expect(searches).toBeLessThanOrEqual(2);
});
