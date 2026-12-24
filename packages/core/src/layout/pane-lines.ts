// The rows and columns that one pane draws, out of the cell range that it spans.
//
// A hidden row (`x:row/@hidden`, `CT_Row`, ECMA-376 Part 1, 18.3.1.73) or a hidden column
// (`x:col/@hidden`, `CT_Col`, 18.3.1.13) has size 0, so a small viewport can span a range with any
// number of them, such as the rows that a filter hides. The window passes each hidden run in one
// search (`nextVisible`) and its limit counts only the lines that it draws. So the cost is in the
// drawn lines, and a hidden run never uses up the limit.

import { nextVisible, type AxisIndex } from './axis.ts';
import type { SheetGeometry } from './grid-geometry.ts';
import type { CellRange } from './panes.ts';

export interface AxisEntry {
  readonly index: number;
  /** Viewport position and size, in points. */
  readonly start: number;
  readonly size: number;
}

/** The drawn lines of a pane. */
export interface ShownWindow {
  readonly rows: readonly AxisEntry[];
  readonly columns: readonly AxisEntry[];
  /** The range of the pane, cut at the last drawn line of an axis that passes the limit. */
  readonly span: CellRange;
  /** Whether a row or a column that shows was left out. */
  readonly cut: boolean;
}

function shownLines(
  axis: AxisIndex,
  first: number,
  last: number,
  shift: number,
  limit: number
): { lines: AxisEntry[]; last: number; cut: boolean } {
  const lines: AxisEntry[] = [];
  for (
    let i = nextVisible(axis, first);
    i !== undefined && i <= last;
    i = nextVisible(axis, i + 1)
  ) {
    if (lines.length >= limit) return { lines, last: lines[limit - 1]!.index, cut: true };
    lines.push({ index: i, start: axis.offsetOf(i) + shift, size: axis.sizeOf(i) });
  }
  return { lines, last, cut: false };
}

/**
 * The rows and columns of `range` that show, at most `limit` of each, moved by `dx` and `dy`
 * points.
 */
export function shownWindow(
  geometry: SheetGeometry,
  range: CellRange,
  dx: number,
  dy: number,
  limit: number
): ShownWindow {
  const rows = shownLines(geometry.rows, range.firstRow, range.lastRow, dy, limit);
  const cols = shownLines(geometry.columns, range.firstCol, range.lastCol, dx, limit);
  return {
    rows: rows.lines,
    columns: cols.lines,
    span: { ...range, lastRow: rows.last, lastCol: cols.last },
    cut: rows.cut || cols.cut,
  };
}

/**
 * The ranges of `merges`, sorted by first row, that hold a row of `rows`. A merged range whose rows
 * are all hidden draws nothing, so its cells are not read. One pass over both lists.
 */
export function mergesInRows(
  merges: readonly CellRange[],
  rows: readonly AxisEntry[]
): CellRange[] {
  let at = 0;
  return merges.filter((m) => {
    while (at < rows.length && rows[at]!.index < m.firstRow) at += 1;
    return at < rows.length && rows[at]!.index <= m.lastRow;
  });
}

/** Whether a merged range holds a column of `columns`. The cost is one search. */
export function meetsColumns(merge: CellRange, columns: readonly AxisEntry[]): boolean {
  let lo = 0;
  let hi = columns.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (columns[mid]!.index < merge.firstCol) lo = mid + 1;
    else hi = mid;
  }
  return lo < columns.length && columns[lo]!.index <= merge.lastCol;
}
