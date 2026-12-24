// The move of Enter and Tab inside a selection of many cells, DOM-free: the active cell goes
// through the cells that show, in reading order for Tab and by columns for Enter, and the selection
// stays. The standard states no keys, so these are rules of the editor:
// - A hidden row or column is passed (`x:row/@hidden`, `CT_Row`, ECMA-376 Part 1, 18.3.1.73, and
//   `x:col/@hidden`, `CT_Col`, 18.3.1.13), however long the hidden run is.
// - A merged range that shows is one stop, at its first shown cell. The active cell is then its
//   top-left cell, which holds its content (`x:mergeCells`, `CT_MergeCells`, 18.3.1.55), also when
//   the row or column of that cell is hidden.
// - A selection that shows no other cell is one cell for these keys: they leave it. So a second
//   entry never replaces the first one while the sheet shows a cell to go to. After a refused entry,
//   they stay (`held-entry.ts`).
//
// The search visits the merged ranges that it meets and one cell for each line, never the cells
// that a range names. A line that merged ranges cover whole ends one of them, or shows the start of
// one.

import type { GridPoint, GridRange, GridSelection } from '../contracts/index.ts';
import type { CellRange } from '../layout/index.ts';
import { selectionRanges } from '../automation/structure-commands.ts';
import { activeRangeIndex, inRange, mergeAt, samePoint, type Merges } from './selection.ts';
import { shownFrom, type HiddenLines, type LineAxis } from './sheet-facts.ts';

/** A stop of Enter or Tab, and whether the move went past the end of the range to reach it. */
interface Stop {
  readonly at: GridPoint;
  readonly wrapped: boolean;
}

const firstOf = (m: CellRange, axis: LineAxis) => (axis === 'row' ? m.firstRow : m.firstCol);
const lastOf = (m: CellRange, axis: LineAxis) => (axis === 'row' ? m.lastRow : m.lastCol);

/**
 * The next stop inside `range` after the active cell `at`, by rows (`byRow`, for Tab) or by columns
 * (for Enter), forward or back (`dir`), with a wrap at the range edges. With no `at`, the first
 * stop. Undefined when the range shows no other cell. The lines before a frozen band take no step,
 * unless the range lies wholly before the band.
 */
export function cycleInRange(
  range: GridRange,
  at: GridPoint | undefined,
  byRow: boolean,
  dir: 1 | -1,
  hidden: HiddenLines,
  merges: Merges = []
): Stop | undefined {
  // The keys go along the inner axis, and then to the next line of the outer axis.
  const [outer, inner]: [LineAxis, LineAxis] = byRow ? ['row', 'col'] : ['col', 'row'];
  const { start, end } = range;
  const { firstRow = 0, firstCol = 0 } = hidden;
  const low = {
    row: firstRow <= end.row ? Math.max(start.row, firstRow) : start.row,
    col: firstCol <= end.col ? Math.max(start.col, firstCol) : start.col,
  };
  const shown = (axis: LineAxis, i: number, d: 1 | -1 = dir) =>
    shownFrom(hidden, axis, i, d, low[axis], end[axis]);
  const from = dir > 0 ? low : end;
  // With no shown line on one axis, no cell shows. Past this, each line has a shown cell.
  if (shown('row', from.row) === undefined || shown('col', from.col) === undefined)
    return undefined;

  /** Where a merged range stops the keys: its first shown cell, when `range` holds its top-left. */
  const stopOf = (m: CellRange): GridPoint | undefined => {
    if (!inRange(range, { row: m.firstRow, col: m.firstCol })) return undefined;
    const row = shown('row', m.firstRow, 1);
    const col = shown('col', m.firstCol, 1);
    if (row === undefined || col === undefined || row > m.lastRow || col > m.lastCol)
      return undefined;
    return { row, col };
  };
  const met = merges
    .filter(
      (m) =>
        m.firstRow <= end.row &&
        m.lastRow >= low.row &&
        m.firstCol <= end.col &&
        m.lastCol >= low.col
    )
    .sort((a, b) =>
      dir > 0 ? firstOf(a, outer) - firstOf(b, outer) : lastOf(b, outer) - lastOf(a, outer)
    );

  /** The first stop from line `line` on, and in that line from `cell` on. */
  const search = (line: number | undefined, cell?: number): GridPoint | undefined => {
    let taken = 0;
    let open: CellRange[] = [];
    while (line !== undefined) {
      const o = line;
      // The merged ranges that meet this line, in the order of the keys.
      while (
        taken < met.length &&
        (dir > 0 ? firstOf(met[taken]!, outer) <= o : lastOf(met[taken]!, outer) >= o)
      )
        open.push(met[taken++]!);
      open = open
        .filter((m) => firstOf(m, outer) <= o && lastOf(m, outer) >= o)
        .sort((a, b) => dir * (firstOf(a, inner) - firstOf(b, inner)));
      let next = dir > 0 ? Infinity : -Infinity;
      let k = 0;
      let i = shown(inner, cell ?? from[inner]);
      while (i !== undefined) {
        while (
          k < open.length &&
          (dir > 0 ? lastOf(open[k]!, inner) < i : firstOf(open[k]!, inner) > i)
        )
          k += 1;
        const m = open[k];
        if (!m || firstOf(m, inner) > i || lastOf(m, inner) < i)
          return byRow ? { row: o, col: i } : { row: i, col: o };
        const stop = stopOf(m);
        if (stop && stop[outer] === o && stop[inner] === i)
          return { row: m.firstRow, col: m.firstCol };
        // Pass the rest of the merged range in this line, or back to its stop.
        const pass: number = dir > 0 ? lastOf(m, inner) + 1 : firstOf(m, inner) - 1;
        const back = stop !== undefined && stop[outer] === o && stop[inner] < i;
        // The first line that this merged range can leave to another cell, or stop the keys on.
        const until: number =
          dir > 0
            ? lastOf(m, outer) + 1
            : stop && stop[outer] < o
              ? stop[outer]
              : firstOf(m, outer) - 1;
        next = dir > 0 ? Math.min(next, until) : Math.max(next, until);
        i = shown(inner, dir < 0 && back ? stop[inner] : pass);
      }
      // A line that is searched from its middle can hold a stop before it: it says nothing more.
      line = shown(outer, cell === undefined && Number.isFinite(next) ? next : o + dir);
      cell = undefined;
    }
    return undefined;
  };

  const own = at && mergeAt(merges, at);
  const here = (own && stopOf(own)) ?? at;
  if (here) {
    const line = shown(outer, here[outer]);
    const found = search(line, line === here[outer] ? here[inner] + dir : undefined);
    if (found) return { at: found, wrapped: false };
  }
  const found = search(shown(outer, from[outer]));
  const same = own ? { row: own.firstRow, col: own.firstCol } : at;
  if (!found || (same && samePoint(found, same))) return undefined;
  return { at: found, wrapped: true };
}

/**
 * Whether Enter and Tab move the active cell inside `range` and keep it: a range of more than
 * one cell, unless it is one merged cell, which is one cell (Tab steps over it, and leaves the
 * grid at its edge).
 */
function cyclesIn(range: GridRange, at: GridPoint, merges: Merges): boolean {
  if (range.start.row === range.end.row && range.start.col === range.end.col) return false;
  const m = mergeAt(merges, at);
  return !(
    m &&
    m.firstRow === range.start.row &&
    m.lastRow === range.end.row &&
    m.firstCol === range.start.col &&
    m.lastCol === range.end.col
  );
}

/**
 * The selection after Enter or Tab moves the active cell from `at`: the next cell of the range that
 * holds it (`cycleInRange`). In a selection of several ranges, a step past the last cell of that
 * range (the first, with `dir` -1) goes on to the first (last) cell of the next (previous) range
 * that shows a cell, in the order of selection, with a wrap; every range stays selected. Null when
 * the selection shows no other cell: the keys then move as from one cell.
 */
export function cycleSelection(
  sel: GridSelection,
  at: GridPoint,
  byRow: boolean,
  dir: 1 | -1,
  hidden: HiddenLines,
  merges: Merges
): GridSelection | null {
  const ranges = selectionRanges(sel);
  const index = activeRangeIndex(sel);
  const own = ranges[index]!;
  const next = cyclesIn(own, at, merges)
    ? cycleInRange(own, at, byRow, dir, hidden, merges)
    : undefined;
  if (next && (ranges.length === 1 || !next.wrapped)) return { ...sel, active: next.at };
  for (let k = 1; k < ranges.length; k += 1) {
    const to = (index + dir * k + k * ranges.length) % ranges.length;
    const range = ranges[to]!;
    let active = cycleInRange(range, undefined, byRow, dir, hidden, merges)?.at;
    // A range that starts at the same cell goes on to its next one, so each step leaves the cell.
    if (active && samePoint(active, at))
      active = cycleInRange(range, at, byRow, dir, hidden, merges)?.at;
    if (active) return { ...sel, active, anchor: active, range, activeRange: to };
  }
  return next ? { ...sel, active: next.at } : null;
}
