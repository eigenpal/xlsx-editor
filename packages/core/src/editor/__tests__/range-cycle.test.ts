// The stops of Enter and Tab inside a range (`range-cycle.ts`) equal those of a walk over each
// cell, and the search does not grow with the cells of the range.

import { describe, expect, test } from 'bun:test';
import type { GridPoint, GridRange } from '../../contracts/index.ts';
import type { CellRange } from '../../layout/index.ts';
import { MAX_COLS, MAX_ROWS } from '../../store/index.ts';
import { cycleInRange, cycleSelection } from '../range-cycle.ts';
import { inRange, mergeAt } from '../selection.ts';
import type { HiddenLines } from '../sheet-facts.ts';
import { linesOf } from './lines-of.ts';

const merge = (
  firstRow: number,
  firstCol: number,
  lastRow: number,
  lastCol: number
): CellRange => ({
  firstRow,
  firstCol,
  lastRow,
  lastCol,
});
const box = (top: number, left: number, bottom: number, right: number): GridRange => ({
  start: { row: top, col: left },
  end: { row: bottom, col: right },
});

/** Each stop of `range` in the order of the keys, from a walk over its cells. */
function stops(range: GridRange, byRow: boolean, hidden: HiddenLines, merges: CellRange[]) {
  const lines = (axis: 'row' | 'col', first = 0) => {
    const from = first <= range.end[axis] ? Math.max(first, range.start[axis]) : range.start[axis];
    const out: number[] = [];
    for (let i = from; i <= range.end[axis]; i += 1) if (!hidden[axis](i)) out.push(i);
    return out;
  };
  const [rows, cols] = [lines('row', hidden.firstRow), lines('col', hidden.firstCol)];
  const cells = byRow
    ? rows.flatMap((row) => cols.map((col) => ({ row, col })))
    : cols.flatMap((col) => rows.map((row) => ({ row, col })));
  const out: GridPoint[] = [];
  const taken = new Set<CellRange>();
  for (const cell of cells) {
    const m = mergeAt(merges, cell);
    if (!m) out.push(cell);
    else if (!taken.has(m) && inRange(range, { row: m.firstRow, col: m.firstCol })) {
      taken.add(m);
      out.push({ row: m.firstRow, col: m.firstCol });
    }
  }
  return out;
}

test('the stops equal a walk over the cells, in both orders and directions', () => {
  let seed = 11;
  const next = () => (seed = (seed * 1103515245 + 12345) % 2 ** 31) / 2 ** 31;
  const int = (n: number) => Math.floor(next() * n);
  let checked = 0;
  for (let round = 0; round < 600; round += 1) {
    const share = [0, 0.3, 0.8][int(3)]!;
    const hide = (n: number) => Array.from({ length: n }, () => next() < share);
    const [rows, cols] = [hide(14), hide(14)];
    const first = next() < 0.3 ? { firstRow: int(6), firstCol: int(4) } : {};
    const hidden = linesOf({ row: (i) => rows[i] ?? false, col: (i) => cols[i] ?? false }, first);
    const merges: CellRange[] = [];
    for (let k = 0; k < int(12); k += 1) {
      const [r, col] = [int(10), int(10)];
      const m = merge(r, col, r + int(5), col + int(5));
      const meets = merges.some(
        (o) =>
          o.firstRow <= m.lastRow &&
          m.firstRow <= o.lastRow &&
          o.firstCol <= m.lastCol &&
          m.firstCol <= o.lastCol
      );
      if (!meets && (m.lastRow > m.firstRow || m.lastCol > m.firstCol)) merges.push(m);
    }
    merges.sort((a, b) => a.firstRow - b.firstRow || a.firstCol - b.firstCol);
    // Whole rows and columns do not grow over merged ranges, so an edge can cut one.
    const [top, left] = [int(8), int(8)];
    const range = box(top, left, top + int(7), left + int(7));
    for (const byRow of [true, false]) {
      const all = stops(range, byRow, hidden, merges);
      for (const dir of [1, -1] as const) {
        const start = cycleInRange(range, undefined, byRow, dir, hidden, merges);
        expect({ round, byRow, dir, at: start?.at }).toEqual({
          round,
          byRow,
          dir,
          at: all.at(dir > 0 ? 0 : -1),
        });
        for (const [k, at] of all.entries()) {
          const to = (k + dir + all.length) % all.length;
          const want =
            all.length > 1 ? { at: all[to]!, wrapped: dir > 0 ? to <= k : to >= k } : undefined;
          const got = cycleInRange(range, at, byRow, dir, hidden, merges);
          expect({ round, byRow, dir, at, got }).toEqual({ round, byRow, dir, at, got: want });
          checked += 1;
        }
      }
    }
  }
  expect(checked).toBeGreaterThan(10_000);
});

describe('the cost', () => {
  /** The stop after `at`, and the count of the searches for a shown line. */
  const cost = (
    range: GridRange,
    at: GridPoint,
    byRow: boolean,
    dir: 1 | -1,
    merges: CellRange[]
  ) => {
    let searches = 0;
    const lines = linesOf();
    const hidden: HiddenLines = {
      ...lines,
      next: (...a) => ((searches += 1), lines.next(...a)),
    };
    return { stop: cycleInRange(range, at, byRow, dir, hidden, merges)?.at, searches };
  };
  const SHEET = box(0, 0, MAX_ROWS - 1, MAX_COLS - 1);

  test('a tall merged range is passed in one step', () => {
    const tall = [merge(0, 0, MAX_ROWS - 2, 0), merge(0, 1, MAX_ROWS - 2, 1)];
    const range = box(0, 0, MAX_ROWS - 1, 1);
    const r = cost(range, { row: 0, col: 1 }, true, 1, tall);
    expect(r.stop).toEqual({ row: MAX_ROWS - 1, col: 0 });
    expect(r.searches).toBeLessThan(40);
    expect(cost(range, { row: MAX_ROWS - 1, col: 0 }, true, -1, tall)).toMatchObject({
      stop: { row: 0, col: 1 },
    });
  });

  test('the whole sheet as tall merged ranges side by side costs its merged ranges', () => {
    // Each one ends at another row, so each line of the search meets all of them at first.
    const n = 2000;
    const merges = Array.from({ length: n }, (_, i) => merge(0, i, MAX_ROWS - 1 - (i % 7), i));
    const range = box(0, 0, MAX_ROWS - 1, n - 1);
    for (const dir of [1, -1] as const) {
      const at = { row: 0, col: dir > 0 ? n - 1 : 0 };
      expect(cost(range, at, true, dir, merges).searches).toBeLessThan(20 * n);
    }
  });

  test('merged rows that a selected column crosses cost one step each', () => {
    // A1:C1 to A20000:C20000: no top-left cell is in column B, so the first stop is B20001.
    const n = 20_000;
    const merges = Array.from({ length: n }, (_, i) => merge(i, 0, i, 2));
    const band = box(0, 1, MAX_ROWS - 1, 1);
    for (const byRow of [true, false]) {
      const r = cost(band, { row: MAX_ROWS - 1, col: 1 }, byRow, 1, merges);
      expect(r.stop).toEqual({ row: n, col: 1 });
      expect(r.searches).toBeLessThan(5 * n);
    }
    expect(cost(SHEET, { row: 0, col: 0 }, false, 1, merges).searches).toBeLessThan(20);
  });
});

test('ranges that share a cell: each step leaves the cell', () => {
  const ranges = [box(0, 0, 0, 0), box(0, 0, 1, 0)];
  const at = { row: 0, col: 0 };
  const sel = { sheetIndex: 0, active: at, anchor: at, range: ranges[0]!, ranges, activeRange: 0 };
  const next = cycleSelection(sel, at, false, 1, linesOf(), []);
  expect([next?.active, next?.activeRange]).toEqual([{ row: 1, col: 0 }, 1]);
});
