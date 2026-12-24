// A window over a long run of hidden rows (`x:row/@hidden`, `CT_Row`, ECMA-376 Part 1, 18.3.1.73)
// or hidden columns (`x:col/@hidden`, `CT_Col`, 18.3.1.13). The run has no size, so the lines after
// it are in the window. The limit of a pane counts the lines that it draws, and the work of the
// layout does not grow with the run.

import { beforeAll, describe, expect, test } from 'bun:test';
import {
  buildXlsx,
  c,
  row,
  type FixtureSheet,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';
import { columnLetters } from '../../store/cell-ref.ts';
import { readXlsx, type XlsxPackage } from '../../store/package/package.ts';
import { WorkbookDocumentStore } from '../../store/index.ts';
import { PRINT_PROFILE } from '../metrics.ts';
import {
  layoutSheet,
  layoutWorkTestRecorder,
  MAX_WINDOW,
  type SheetLayout,
} from '../sheet-layout.ts';
import type { TextMeasurer } from '../text/measurer.ts';
import { substituteMeasurer } from './test-fonts.ts';

let measurer: TextMeasurer;
beforeAll(async () => {
  measurer = await substituteMeasurer();
});

const VIEW = { width: 400, height: 200, scrollX: 0, scrollY: 0 };
const HIDDEN = 'hidden="1"';

function open(
  sheet: Partial<FixtureSheet>,
  styles?: FixtureWorkbook['styles']
): WorkbookDocumentStore {
  const bytes = buildXlsx({
    sheets: [{ name: 'S', rows: '', ...sheet }],
    ...(styles ? { styles } : {}),
  });
  const r = readXlsx(bytes);
  if (!r.ok) throw new Error('read');
  return new WorkbookDocumentStore(r.pkg);
}
const layout = (pkg: XlsxPackage, viewport = VIEW): SheetLayout =>
  layoutSheet(pkg, 'S', viewport, { measurer, profile: PRINT_PROFILE })!;
const body = (l: SheetLayout) => l.panes[l.panes.length - 1]!;
const cellsOf = (l: SheetLayout) =>
  l.panes.flatMap((p) => p.texts).map((t) => `${columnLetters(t.col + 1)}${t.row + 1}`);

/** Row 1, `hidden` hidden rows with a value, then 40 rows that show. */
const ledger = (hidden: number) =>
  row(1, [c('A1', 1)]) +
  Array.from({ length: hidden }, (_, i) => row(i + 2, [c(`A${i + 2}`, i)], HIDDEN)).join('') +
  Array.from({ length: 40 }, (_, i) => row(hidden + 2 + i, [c(`A${hidden + 2 + i}`, i)])).join('');
/** Columns A, `hidden` hidden columns with a value in each row, then 10 columns that show. */
const wide = (hidden: number, rows = 1): Partial<FixtureSheet> => ({
  cols: `<cols><col min="2" max="${hidden + 1}" width="9" hidden="1"/></cols>`,
  rows: Array.from({ length: rows }, (_, r) =>
    row(
      r + 1,
      Array.from({ length: hidden + 11 }, (_, k) => c(`${columnLetters(k + 1)}${r + 1}`, k))
    )
  ).join(''),
});

describe('the lines after a long hidden run', () => {
  test('rows: the row after 4,999 hidden rows is next to row 1', () => {
    const l = layout(open({ rows: ledger(4999) }).package);
    const { rows, range } = body(l);
    expect(rows.slice(0, 3).map((r) => r.index)).toEqual([0, 5000, 5001]);
    expect(rows[1]!.start).toBe(rows[0]!.start + rows[0]!.size);
    // The rows fill the window, and each one is in the range of the pane.
    const last = rows[rows.length - 1]!;
    expect(last.start + last.size).toBeGreaterThanOrEqual(VIEW.height);
    expect(range.lastRow).toBeGreaterThanOrEqual(last.index);
    expect(cellsOf(l).slice(0, 3)).toEqual(['A1', 'A5001', 'A5002']);
    expect(l.problems).toEqual([]);
  });

  test('columns: the column after 4,999 hidden columns is next to column A', () => {
    const l = layout(open(wide(4999)).package);
    const { columns } = body(l);
    expect(columns.slice(0, 3).map((k) => k.index)).toEqual([0, 5000, 5001]);
    expect(columns[1]!.start).toBe(columns[0]!.start + columns[0]!.size);
    expect(cellsOf(l).slice(0, 2)).toEqual(['A1', `${columnLetters(5001)}1`]);
    expect(l.problems).toEqual([]);
  });

  test('a window that scrolls to each side of the run, and frozen rows and columns', () => {
    const pkg = open({
      ...wide(3000, 3),
      viewChildren: '<pane xSplit="1" ySplit="1" state="frozen"/>',
    }).package;
    const l = layout(pkg);
    expect(l.panes).toHaveLength(4);
    expect(body(l).columns[0]!.index).toBe(3001);
    expect(l.panes[0]!.columns.map((k) => k.index)).toEqual([0]);

    const long = open({ rows: ledger(4999) }).package;
    const size = layout(long).geometry.rows.sizeOf(0);
    const past = body(layout(long, { ...VIEW, scrollY: size }));
    expect([past.rows[0]!.index, past.rows[0]!.start]).toEqual([5000, 0]);
    const half = body(layout(long, { ...VIEW, scrollY: size / 2 }));
    expect(half.rows.slice(0, 2).map((r) => [r.index, r.start])).toEqual([
      [0, -size / 2],
      [5000, size / 2],
    ]);
  });

  test('a frozen band that holds the run shows the row after it', () => {
    const l = layout(
      open({ rows: ledger(4999), viewChildren: '<pane ySplit="5001" state="frozen"/>' }).package
    );
    expect(l.panes[0]!.rows.map((r) => r.index)).toEqual([0, 5000]);
    expect(body(l).rows[0]!.index).toBe(5001);
    expect(l.problems).toEqual([]);
  });

  test('a value typed after the run shows at the next layout', () => {
    const store = open({ rows: ledger(4999) });
    layout(store.package);
    const typed = (ref: string, value: number) =>
      store.transact([{ op: 'setCellValue', sheet: 'S', ref, value: { type: 'number', value } }]);
    expect([typed('B1', 1).ok, typed('B5001', 2).ok]).toEqual([true, true]);
    expect(cellsOf(layout(store.package)).slice(0, 4)).toEqual(['A1', 'B1', 'A5001', 'B5001']);
  });
});

describe('the limit of a pane', () => {
  const HUGE = { width: 1e6, height: 1e6, scrollX: 0, scrollY: 0 };

  test('counts the rows and columns that show, and records only a line that it leaves out', () => {
    // Every other row to row 6,000 is hidden, and every row after it shows.
    const l = layout(
      open({
        rows: Array.from({ length: 3000 }, (_, i) => row(2 * i + 2, [], HIDDEN)).join(''),
        cols: '<cols><col min="2" max="3001" width="9" hidden="1"/></cols>',
      }).package,
      HUGE
    );
    const { rows, columns, range } = body(l);
    expect([rows.length, columns.length]).toEqual([MAX_WINDOW, MAX_WINDOW]);
    expect(rows[MAX_WINDOW - 1]!.index).toBe(2 * (MAX_WINDOW - 1));
    expect(columns[MAX_WINDOW - 1]!.index).toBe(3000 + MAX_WINDOW - 1);
    expect([range.lastRow, range.lastCol]).toEqual([
      rows[MAX_WINDOW - 1]!.index,
      columns[MAX_WINDOW - 1]!.index,
    ]);
    expect(l.problems).toEqual([{ code: 'window-truncated' }]);
  });

  test('a sheet that hides every row draws none and records nothing', () => {
    const l = layout(
      open({ formatPr: 'defaultRowHeight="0" customHeight="1"', rows: row(1, [c('A1', 1)]) })
        .package,
      HUGE
    );
    expect(body(l).rows).toEqual([]);
    expect(l.problems.filter((p) => p.code !== 'window-truncated')).toEqual([]);
  });

  test('with a default row height of 0, a row far down that has a height shows', () => {
    const l = layout(
      open({
        formatPr: 'defaultRowHeight="0" customHeight="1"',
        rows: row(1_000_000, [c('A1000000', 1)], 'ht="20" customHeight="1"'),
      }).package
    );
    expect(body(l).rows.map((r) => r.index)).toEqual([999_999]);
    expect(cellsOf(l)).toEqual(['A1000000']);
  });
});

describe('the work of a window over a hidden run', () => {
  const work = layoutWorkTestRecorder();
  /** The work of a second layout, whose geometry is cached, without the search depth. */
  const workOf = (pkg: XlsxPackage) => {
    layout(pkg);
    work.reset();
    layout(pkg);
    const { searchSteps: _steps, reset: _reset, ...counts } = { ...work };
    return counts;
  };

  test('is the same for 10 hidden rows and for 20,000', () => {
    expect(workOf(open({ rows: ledger(20_000) }).package)).toEqual(
      workOf(open({ rows: ledger(10) }).package)
    );
  });

  test('is the same for 100 hidden columns with values and for 10,000', () => {
    const small = workOf(open(wide(100, 3)).package);
    expect(small.keySteps).toBeGreaterThan(0);
    expect(workOf(open(wide(10_000, 3)).package)).toEqual(small);
  });
});

describe('merged ranges and formats in a hidden run', () => {
  const styles = {
    fills: [
      '<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill>',
    ],
    cellXfs: ['<xf numFmtId="0" fontId="0" fillId="2" borderId="0" applyFill="1"/>'],
  };

  test('a merged range that shows no row or no column draws nothing and is not read', () => {
    const merges = Array.from({ length: 2000 }, (_, i) => `A${2 * i + 2}:B${2 * i + 3}`);
    const pkg = open(
      {
        rows:
          row(1, [c('A1', 1)]) +
          Array.from({ length: 4999 }, (_, i) =>
            row(i + 2, [c(`A${i + 2}`, i, { s: 1 })], HIDDEN)
          ).join(''),
        merges,
      },
      styles
    ).package;
    const work = layoutWorkTestRecorder();
    layout(pkg);
    work.reset();
    const l = layout(pkg);
    expect(body(l).cells).toEqual([]);
    expect(cellsOf(l)).toEqual(['A1']);
    expect(work.looked).toBeLessThan(10);
  });

  test('a merged range across the run keeps its rectangle and its text', () => {
    const pkg = open(
      { rows: ledger(4999).replace('<v>1</v>', '<v>7</v>'), merges: ['A1:B5001'] },
      styles
    ).package;
    const l = layout(pkg);
    const [first, second] = body(l).rows;
    const text = body(l).texts.find((t) => t.row === 0)!;
    expect(text.clip.height).toBe(first!.size + second!.size);
    expect(cellsOf(l).slice(0, 2)).toEqual(['A1', 'A5002']);
  });

  test('a column format fills the empty cells of the shown columns only', () => {
    const l = layout(
      open(
        {
          cols: '<cols><col min="2" max="5000" width="9" style="1" hidden="1"/><col min="5001" max="5001" width="9" style="1"/></cols>',
        },
        styles
      ).package
    );
    const { cells, rows } = body(l);
    expect(cells).toHaveLength(rows.length);
    expect(new Set(cells.map((b) => b.col))).toEqual(new Set([5000]));
  });
});
