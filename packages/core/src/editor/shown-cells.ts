// The cells of a selection that no record hides, DOM-free. A clear, a format, a copy, a cut, and a
// paste change or read only these cells, so a command never changes or exports a cell that a
// filter or the user hid. A hidden row is `x:row/@hidden` (`CT_Row`, ECMA-376 Part 1, 18.3.1.73),
// and a filter hides rows in the same way (`x:autoFilter`, `CT_AutoFilter`, 18.3.1.2). A hidden
// column is `x:col/@hidden` (`CT_Col`, 18.3.1.13). The standard does not tell a row that a filter
// hides from one that a user hides, so one rule applies to both. `hiddenLines(sheet).own`
// (`sheet-facts.ts`) decides what is hidden: a line of size 0 counts too. A line before a frozen
// band is only out of the window, as a line that is scrolled away, so it counts as shown here. The
// typed ops of the store keep their meaning: an op on a range still names each cell.
//
// A merged range keeps its content in its top-left cell (`x:mergeCells`, `CT_MergeCells`,
// 18.3.1.55), and the grid shows it while one row and one column of the range show. So that cell
// counts as shown, also when its own row or column is hidden.
//
// The walks read the rows and the `x:col` elements that exist, never the lines that a range names.
// The shown columns are read once for each `x:cols` element, and a run of hidden rows that a search
// passed is passed in one step later, so the merged ranges of a file do not repeat that work.
// Few pieces become one range op each. More pieces become one op for each cell, which the
// store applies in one pass, up to `MAX_FORMAT_NEW_CELLS` cells. Past that, the command is refused
// whole with `hidden-ranges`.
//
// A connected editor holds the cells of the last receipt, so a cell that it shows empty can get a
// value from a command that waits. A range op clears that cell too, and an op for each cell must name
// it (`waitingIn`).
//
// On a protected sheet (`x:sheetProtection`, 18.3.1.85), a clear of a range reads the lock
// (`x:protection/@locked`, 18.8.33) of the cells that hold content, and a write to one cell reads the
// lock of that cell, also when it is empty. The pieces of a range keep the rule of the range: a clear
// leaves out a locked cell that holds nothing (`lockedBlank`), and never one that holds content.

import type { GridPoint, GridRange, GridSelection } from '../contracts/index.ts';
import { clearOps, type ClearKind } from '../automation/index.ts';
import { selectionRanges } from '../automation/structure-commands.ts';
import { mergeAnchoredAt, mergedRanges, mergesIn } from '../layout/panes.ts';
import {
  attr,
  cellKey,
  clearRangeBlocker,
  columnFormats,
  formatCellRef,
  formatIndex,
  readSheetProtection,
  rowFormat,
  sheetIndex,
  xmlPartOf,
  MAX_COLS,
  MAX_ROWS,
  MAX_FORMAT_NEW_CELLS,
  type RangeBox,
  type SheetIndex,
  type WorkbookOp,
  type XlsxPackage,
  type XmlPart,
} from '../store/index.ts';
import { isSharedMaster } from '../store/store/shared-formulas.ts';
import { arrayFormulaWhere, cellChildBlocker, holdsWrappedValue } from '../store/store/cells.ts';
import { cellsInBox } from '../store/store/cells-in-box.ts';
import { clearsValue } from '../store/store/clear-range.ts';
import { sheetLocks, type SheetLocks } from '../store/store/sheet-protection.ts';
import { rangeMasterBlocker } from '../store/workbook/cell-formula.ts';
import {
  isValued,
  lowerBoundInt,
  recordAfter,
  recordBefore,
  type CellEntry,
} from '../store/workbook/row-trie.ts';
import {
  cellRowsBetween,
  indexTree,
  rowRecordOf,
  rowsBetween,
} from '../store/workbook/sheet-index.ts';
import { refusalOf, type EditRefusal } from './cell-input.ts';
import { hiddenLines, shownColumns, type LineRun, type SheetHiddenLines } from './sheet-facts.ts';

/** The most pieces that become one range op each: every such op rebuilds the rows of the sheet. */
export const MAX_RANGE_PIECES = 32;

/** Shown rows or columns next to each other, 0-based and inclusive. */
type Run = LineRun;

type Axis = 'row' | 'col';

const WHOLE_SHEET: GridRange = {
  start: { row: 0, col: 0 },
  end: { row: MAX_ROWS - 1, col: MAX_COLS - 1 },
};

/**
 * The 0-based rows after `first` where the hidden state can change, ascending: each stored row to
 * `last`, the row after it, and the row after `last`. Rows between two of them are alike.
 */
function* rowBreaks(sheet: SheetIndex, first: number, last: number): Generator<number> {
  const stored =
    rowsBetween(sheet, first, last) ??
    [...sheet.rows.keys()]
      .filter((row) => row >= first && row <= last)
      .sort((a, b) => a - b)
      .map((row) => ({ row }));
  let from = first;
  for (const { row } of stored) {
    if (row > from) yield row;
    yield (from = row + 1);
  }
  if (from <= last) yield last + 1;
}

/** The index of the first run of an ascending list that ends at `v` or after it. */
function runFrom(runs: readonly Run[], v: number): number {
  let lo = 0;
  let hi = runs.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (runs[mid]!.last < v) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

/** Whether a run of an ascending list has a line of `[first, last]`. */
export function runsMeet(runs: readonly Run[], first: number, last: number): boolean {
  const run = runs[runFrom(runs, first)];
  return run !== undefined && first <= last && run.first <= last;
}

/** The shown lines of `[first, last]` as runs, ascending. The walk is lazy. */
export function* shownRuns(
  sheet: SheetIndex,
  axis: Axis,
  first: number,
  last: number
): Generator<Run> {
  if (first > last) return;
  if (axis === 'col') {
    const runs = shownColumns(sheet);
    for (let i = runFrom(runs, first); i < runs.length && runs[i]!.first <= last; i += 1)
      yield { first: Math.max(first, runs[i]!.first), last: Math.min(last, runs[i]!.last) };
    return;
  }
  const hidden = hiddenLines(sheet).own.row;
  // The first row of the lines that are alike, up to the next break, and of the run that is open.
  let from = first;
  let open: number | undefined;
  for (const at of rowBreaks(sheet, first, last)) {
    if (!hidden(from)) open ??= from;
    else if (open !== undefined) {
      yield { first: open, last: from - 1 };
      open = undefined;
    }
    from = at;
  }
  if (open !== undefined) yield { first: open, last };
}

/** For each sheet index, hidden rows and a later row with only hidden rows between them. */
const passed = new WeakMap<SheetIndex, Map<number, number>>();

/**
 * Whether a line of `[first, last]` shows. A search of the rows keeps the end of each hidden run
 * that it passed, so many searches over the same rows, one for each merged range of a file, read
 * each row about once.
 */
export function anyShown(sheet: SheetIndex, axis: Axis, first: number, last: number): boolean {
  if (axis === 'col') return runsMeet(shownColumns(sheet), first, last);
  const hidden = hiddenLines(sheet).own.row;
  const tree = indexTree(sheet);
  if (!tree) return !shownRuns(sheet, 'row', first, last).next().done;
  let ends = passed.get(sheet);
  if (!ends) passed.set(sheet, (ends = new Map()));
  const seen: number[] = [];
  let row = first;
  while (row <= last && hidden(row)) {
    seen.push(row);
    // Rows with no `x:row` are alike, so one step passes them all.
    row =
      ends.get(row) ??
      (rowRecordOf(sheet, row) ? row + 1 : (recordAfter(tree.tree, row)?.row ?? MAX_ROWS));
  }
  for (const at of seen) ends.set(at, row);
  return row <= last;
}

/**
 * The shown line of `[first, last]` that is nearest to `at` in one direction: the first one from `at`
 * on, else the last one before it, or undefined when none shows. Each step of the search passes one
 * stored row, or all the rows that no `x:row` states between two of them, which are alike. So its
 * cost is the hidden rows that the file stores, never the rows that the range names.
 */
function nearestLine(
  sheet: SheetIndex,
  { own }: SheetHiddenLines,
  axis: Axis,
  at: number,
  first: number,
  last: number,
  work?: { steps: number }
): number | undefined {
  if (axis === 'col') {
    const runs = shownColumns(sheet);
    const i = runFrom(runs, Math.max(at, first));
    const [next, prev] = [runs[i], runs[i - 1]];
    if (next && next.first <= last) return Math.max(at, first, next.first);
    // With no shown column from `at` on, the run before ends before `at`.
    return prev && prev.last >= first ? Math.min(prev.last, last) : undefined;
  }
  const hidden = own.row;
  const tree = indexTree(sheet)?.tree;
  let row = Math.max(at, first);
  while (row <= last && hidden(row)) {
    if (work) work.steps += 1;
    row = rowRecordOf(sheet, row) ? row + 1 : (recordAfter(tree, row)?.row ?? MAX_ROWS);
  }
  if (row <= last) return row;
  row = Math.min(at - 1, last);
  while (row >= first && hidden(row)) {
    if (work) work.steps += 1;
    row = rowRecordOf(sheet, row) ? row - 1 : (recordBefore(tree, row)?.row ?? -1);
  }
  return row >= first ? row : undefined;
}

/**
 * The cell that takes the place of `at` as the active cell, inside `within` (the whole sheet by
 * default): `at` itself when it shows, else the nearest shown row and column (`nearestLine`). The
 * lines before a frozen band do not show, so none of them is taken. Undefined when no row or no
 * column of `within` shows.
 */
export type ShownPlace = (at: GridPoint, within?: GridRange) => GridPoint | undefined;

/**
 * The `ShownPlace` of a worksheet part. The part is read only when a place is asked for. `work`
 * counts the steps past hidden rows.
 */
export function shownPlace(
  part: XmlPart | undefined,
  work?: { steps: number }
): ShownPlace | undefined {
  if (!part) return undefined;
  return (at, within = WHOLE_SHEET) => {
    const sheet = sheetIndex(part);
    if (cellShown(sheet, at.row, at.col)) return at;
    const lines = hiddenLines(sheet);
    const { firstRow = 0, firstCol = 0 } = lines;
    const { start, end } = within;
    const top = Math.max(start.row, firstRow);
    const row = nearestLine(sheet, lines, 'row', at.row, top, end.row, work);
    if (row === undefined) return undefined;
    const left = Math.max(start.col, firstCol);
    const col = nearestLine(sheet, lines, 'col', at.col, left, end.col);
    return col === undefined ? undefined : { row, col };
  };
}

/**
 * The first `count` shown lines from `first` to `last`, or null when fewer show. `count` is the
 * size of a paste or a copy, which its caller bounds first.
 */
export function shownLines(
  sheet: SheetIndex,
  axis: Axis,
  first: number,
  last: number,
  count: number
): number[] | null {
  const out: number[] = [];
  for (const run of shownRuns(sheet, axis, first, last))
    for (let i = run.first; i <= run.last; i += 1) {
      out.push(i);
      if (out.length === count) return out;
    }
  return out.length === count ? out : null;
}

/** The count of the shown lines from `first` to `last`. */
export function shownCount(sheet: SheetIndex, axis: Axis, first: number, last: number): number {
  let n = 0;
  for (const run of shownRuns(sheet, axis, first, last)) n += run.last - run.first + 1;
  return n;
}

/** Whether the grid shows the content of a cell (the rule of this file, merged ranges too). */
export function cellShown(sheet: SheetIndex, row: number, col: number): boolean {
  const { own } = hiddenLines(sheet);
  if (!own.row(row) && !own.col(col)) return true;
  const m = mergeAnchoredAt(mergedRanges(sheet.root), row, col);
  return (
    m !== undefined &&
    anyShown(sheet, 'row', m.firstRow, m.lastRow) &&
    anyShown(sheet, 'col', m.firstCol, m.lastCol)
  );
}

/** The shown rows and columns of one range, and the shown top-left cells in its hidden lines. */
export interface ShownRange {
  readonly rows: readonly Run[];
  readonly cols: readonly Run[];
  readonly anchors: readonly GridPoint[];
}

/** The shown part of one range, or null past `MAX_FORMAT_NEW_CELLS` runs. */
function shownPart(sheet: SheetIndex, { start, end }: GridRange): ShownRange | null {
  const runs = (axis: Axis, first: number, last: number): Run[] | null => {
    const out: Run[] = [];
    for (const run of shownRuns(sheet, axis, first, last)) {
      out.push(run);
      if (out.length > MAX_FORMAT_NEW_CELLS) return null;
    }
    return out;
  };
  const rows = runs('row', start.row, end.row);
  const cols = runs('col', start.col, end.col);
  if (!rows || !cols) return null;
  if (whole(rows, start.row, end.row) && whole(cols, start.col, end.col))
    return { rows, cols, anchors: [] };
  const { own } = hiddenLines(sheet);
  const area = { firstRow: start.row, lastRow: end.row, firstCol: start.col, lastCol: end.col };
  const anchors = mergesIn(mergedRanges(sheet.root), area)
    .filter(
      (m) =>
        m.firstRow >= start.row &&
        m.firstCol >= start.col &&
        (own.row(m.firstRow) || own.col(m.firstCol)) &&
        cellShown(sheet, m.firstRow, m.firstCol)
    )
    .map((m) => ({ row: m.firstRow, col: m.firstCol }));
  return { rows, cols, anchors };
}

const whole = (runs: readonly Run[], first: number, last: number): boolean =>
  runs.length === 1 && runs[0]!.first === first && runs[0]!.last === last;

/**
 * What the grid shows of a selection: `all` when no line of it is hidden, `pieces` as ranges when
 * at most `MAX_RANGE_PIECES` cover it, else `parts`. `split` tells that hidden lines part one of
 * its ranges. `hidden-cells` when it shows no cell, and `hidden-ranges` when its shown cells are
 * in more than `MAX_FORMAT_NEW_CELLS` pieces.
 */
export type ShownSelection =
  | { readonly kind: 'all' }
  | {
      readonly kind: 'pieces';
      readonly sheet: SheetIndex;
      readonly selection: GridSelection;
      readonly split: boolean;
    }
  | {
      readonly kind: 'parts';
      readonly sheet: SheetIndex;
      readonly parts: readonly ShownRange[];
      readonly split: boolean;
    }
  | { readonly kind: 'refused'; readonly refusal: EditRefusal };

/** The shown cells of `selection` on a sheet (`ShownSelection`). */
export function shownOf(sheet: SheetIndex, selection: GridSelection): ShownSelection {
  const parts: ShownRange[] = [];
  let pieces = 0;
  let all = true;
  let split = false;
  for (const range of selectionRanges(selection)) {
    const part = shownPart(sheet, range);
    if (!part) return { kind: 'refused', refusal: { code: 'hidden-ranges' } };
    parts.push(part);
    const count = piecesOf(part);
    pieces += count;
    split ||= count > 1;
    all &&=
      whole(part.rows, range.start.row, range.end.row) &&
      whole(part.cols, range.start.col, range.end.col);
  }
  if (all) return { kind: 'all' };
  if (pieces === 0) return { kind: 'refused', refusal: { code: 'hidden-cells' } };
  // Every later step costs its pieces, and a file sets the number of its hidden lines.
  if (pieces > MAX_FORMAT_NEW_CELLS) return { kind: 'refused', refusal: { code: 'hidden-ranges' } };
  if (pieces > MAX_RANGE_PIECES) return { kind: 'parts', sheet, parts, split };
  const ranges = parts.flatMap(rangesOf);
  const { sheetIndex: at, active, anchor } = selection;
  const base = { sheetIndex: at, active, anchor, range: ranges[0]! };
  return {
    kind: 'pieces',
    sheet,
    selection: ranges.length > 1 ? { ...base, ranges } : base,
    split,
  };
}

/** The number of ranges of a part (`rangesOf`). */
const piecesOf = ({ rows, cols, anchors }: ShownRange): number =>
  rows.length * cols.length + anchors.length;

/** The ranges of a part: one for each run of rows and run of columns, and each shown anchor. */
function rangesOf({ rows, cols, anchors }: ShownRange): GridRange[] {
  const out = rows.flatMap((r) =>
    cols.map((c) => ({
      start: { row: r.first, col: c.first },
      end: { row: r.last, col: c.last },
    }))
  );
  for (const at of anchors) out.push({ start: at, end: at });
  return out;
}

/** The count of the cells of the parts. A cell that two ranges of the selection hold counts twice. */
function areaOf(parts: readonly ShownRange[]): number {
  const size = (runs: readonly Run[]) => runs.reduce((n, r) => n + r.last - r.first + 1, 0);
  return parts.reduce((n, p) => n + size(p.rows) * size(p.cols) + p.anchors.length, 0);
}

/** The sheet that a command edits: its package and its sheet entry. */
interface ShownTarget {
  readonly pkg: XlsxPackage;
  readonly entry: { readonly name: string; readonly partName?: string };
}

/**
 * Ops, or why the command is refused before the store sees it. `skipped` is true when the selection
 * holds hidden cells that the ops leave as they are, so the editor can say so.
 */
export type ShownOps =
  { readonly ops: WorkbookOp[]; readonly skipped?: boolean } | { readonly refusal: EditRefusal };

/** What the waiting commands of a connected session can write to one worksheet. */
export interface WaitingWrites {
  /** The cells that the waiting edits fill. */
  readonly cells: readonly GridPoint[];
  /** An undo or a redo waits. It names no cell, so it can fill any cell. */
  readonly steps: boolean;
}

/** The part of a connected session that a clear reads (`EditRoute`). */
export interface ClearSession {
  /** The most ops of one command: the session refuses more. */
  readonly maxOps?: number;
  waitingWrites?(sheet: string): WaitingWrites | null;
}

/** The refusal that a connected session gives for more than `maxOps` ops. */
const OVER_OPS: EditRefusal = { code: 'not-editable', detail: 'command-too-large' };

/** Whether a cell is locked and holds nothing that a clear removes or refuses. */
function lockedBlank(sheet: SheetIndex, locks: SheetLocks | null, row: number, col: number) {
  if (!locks?.at(row, col)) return false;
  const cell = sheet.cells.get(cellKey(row, col))?.el;
  return !cell || !(clearsValue(cell) || holdsWrappedValue(cell));
}

/**
 * The cells of a part that are not locked. Each step of the walk gives a cell or passes a row, a
 * cell, or a column format that the file stores, so locked cells that no file stores cost nothing.
 */
function* unlockedIn(
  sheet: SheetIndex,
  { rows, cols, anchors }: ShownRange,
  locks: SheetLocks
): Generator<GridPoint> {
  const styles = columnFormats(sheet.root, cols[0]?.first ?? 0, cols.at(-1)?.last ?? -1);
  const all = cols.flatMap((c) =>
    Array.from({ length: c.last - c.first + 1 }, (_, i) => c.first + i)
  );
  // The columns whose cells are not locked in a row with no format of its own.
  const open = all.filter((col) => !locks.format(styles.get(col) ?? 0));
  const between = function* (first: number, end: number): Generator<GridPoint> {
    if (open.length > 0)
      for (let row = first; row < end; row += 1) for (const col of open) yield { row, col };
  };
  for (const run of rows) {
    let next = run.first;
    for (const { row, el, cells } of rowsBetween(sheet, run.first, run.last) ?? []) {
      yield* between(next, row);
      next = row + 1;
      const own = rowFormat(el);
      const free = own === undefined ? open : locks.format(own) ? [] : all;
      for (const col of free) if (!sheet.cells.has(cellKey(row, col))) yield { row, col };
      for (const { col } of cells)
        if (runsMeet(cols, col, col) && !locks.at(row, col)) yield { row, col };
    }
    yield* between(next, run.last + 1);
  }
  for (const at of anchors) if (!locks.at(at.row, at.col)) yield at;
}

/**
 * The cells of `parts` that a waiting command can fill, so a clear must name them: each entry that
 * waits, or every cell when an undo or a redo waits. A locked cell is left out: the writer takes no
 * value for it, and a session changes no lock. A cell can come more than once, and a caller stops
 * past the ops of one command, so the walk never grows with the selection.
 */
function* waitingIn(
  sheet: SheetIndex,
  parts: readonly ShownRange[],
  waiting: WaitingWrites | null | undefined,
  locks: SheetLocks | null
): Generator<GridPoint> {
  if (!waiting) return;
  if (waiting.steps) {
    for (const part of parts) {
      if (locks) {
        yield* unlockedIn(sheet, part, locks);
        continue;
      }
      const { rows, cols, anchors } = part;
      for (const r of rows)
        for (let row = r.first; row <= r.last; row += 1)
          for (const c of cols) for (let col = c.first; col <= c.last; col += 1) yield { row, col };
      yield* anchors;
    }
    return;
  }
  const anchors = new Set(parts.flatMap((p) => p.anchors.map((a) => cellKey(a.row, a.col))));
  for (const at of waiting.cells)
    if (
      !locks?.at(at.row, at.col) &&
      (anchors.has(cellKey(at.row, at.col)) ||
        parts.some((p) => runsMeet(p.rows, at.row, at.row) && runsMeet(p.cols, at.col, at.col)))
    )
      yield at;
}

const TOO_MANY: { readonly refusal: EditRefusal } = { refusal: { code: 'hidden-ranges' } };

/**
 * The stored cells of a part, row by row. Each row is read once, however many runs of columns the
 * part has, so the cost is the cells in the rows of the part.
 */
function* storedIn(sheet: SheetIndex, { rows, cols, anchors }: ShownRange): Generator<CellEntry> {
  const [left, right] = [cols[0]?.first ?? 0, cols.at(-1)?.last ?? -1];
  for (const run of rows)
    for (const record of cellRowsBetween(sheet, run.first, run.last) ?? []) {
      let at = 0;
      for (let i = lowerBoundInt(record.cols, left); i < record.byCol.length; i += 1) {
        const cell = record.byCol[i]!;
        if (cell.col > right) break;
        while (cols[at]!.last < cell.col) at += 1;
        if (cols[at]!.first <= cell.col) yield cell;
      }
    }
  for (const { row, col } of anchors) {
    const cell = sheet.cells.get(cellKey(row, col));
    if (cell) yield cell;
  }
}

/**
 * The first array or data table range that meets the shown cells of `parts`, or undefined. A file
 * sets the number of its merged ranges and of its array ranges, so the top-left cells are searched
 * by row and column (`cellsInBox`), never read again for each array range.
 */
export function shownArrayIn(
  part: XmlPart,
  parts: readonly ShownRange[],
  work?: { blocksRead: number }
): string | undefined {
  const anchors = parts.flatMap((p) => p.anchors);
  const holdsAnchor = anchors.length > 0 ? cellsInBox(anchors, work) : () => false;
  return arrayFormulaWhere(
    part,
    (box) =>
      parts.some(
        ({ rows, cols }) => runsMeet(rows, box[0], box[2]) && runsMeet(cols, box[1], box[3])
      ) || holdsAnchor(box)
  );
}

/**
 * The cells of `parts` whose clear of formats writes format 0: the stored cells with another
 * format, and the cells that would show the format of their row or column. Null past
 * `MAX_FORMAT_NEW_CELLS` cells.
 */
function formattedIn(sheet: SheetIndex, parts: readonly ShownRange[]): GridPoint[] | null {
  const plain = new Map<number, GridPoint>();
  const add = (row: number, col: number): boolean => {
    plain.set(cellKey(row, col), { row, col });
    return plain.size <= MAX_FORMAT_NEW_CELLS;
  };
  // Each step adds a cell or passes a stored one. Only a file with a format of its own on many
  // rows and many columns gives more steps, and it is refused.
  let steps = sheet.cells.size + 4 * MAX_FORMAT_NEW_CELLS;
  const bounds = parts.flatMap((p) => p.cols);
  const left = bounds.reduce((n, c) => Math.min(n, c.first), MAX_COLS);
  const right = bounds.reduce((n, c) => Math.max(n, c.last), -1);
  const columns = columnFormats(sheet.root, left, right);
  for (const part of parts) {
    for (const cell of storedIn(sheet, part)) {
      const s = attr(cell.el, 's');
      if (s !== undefined && formatIndex(s) !== 0 && !add(cell.row, cell.col)) return null;
    }
    const { rows, cols, anchors } = part;
    for (const { row, col } of anchors)
      if (
        !sheet.cells.has(cellKey(row, col)) &&
        (rowFormat(sheet.rows.get(row)) ?? columns.get(col) ?? 0) !== 0 &&
        !add(row, col)
      )
        return null;
    const styled = [...columns].filter(([col, xf]) => xf !== 0 && runsMeet(cols, col, col));
    for (const run of rows) {
      for (const record of rowsBetween(sheet, run.first, run.last) ?? []) {
        if (!rowFormat(record.el)) continue;
        for (const c of cols)
          for (let col = c.first; col <= c.last; col += 1) {
            if ((steps -= 1) < 0) return null;
            if (!sheet.cells.has(cellKey(record.row, col)) && !add(record.row, col)) return null;
          }
      }
      for (const [col] of styled)
        for (let row = run.first; row <= run.last; row += 1) {
          if ((steps -= 1) < 0) return null;
          if (sheet.cells.has(cellKey(row, col))) continue;
          if (rowFormat(sheet.rows.get(row)) === undefined && !add(row, col)) return null;
        }
    }
  }
  return [...plain.values()];
}

/** The ops of `clearManyOps` that empty a cell. An empty entry writes the same op (`emptiesCell`). */
const clearing = new WeakSet<WorkbookOp>();

/**
 * Whether a clear made `op` to empty one cell. A typed or pasted empty entry has the same op name
 * and value, so only the op itself tells the two apart, as in the paste of a cut, which has both. A
 * copy of the op is an entry again.
 */
export const emptiesCell = (op: WorkbookOp): boolean => clearing.has(op);

/**
 * The ops that clear many pieces, one op for each cell that the clear changes. The store applies a
 * run of them in one pass. A shared formula master needs a pass of its own, which keeps the
 * formulas of the cells that stay, so at most `MAX_RANGE_PIECES` of them clear. A cell that the
 * store would refuse is refused here, because it would end the pass. A protected sheet keeps the
 * protection of each cell, which only a range clear does, so a clear of formats is refused there.
 * With a `session`, it also names the cells that a waiting command can fill (`waitingIn`). Such a
 * list past `maxOps` stops one op after it, and the session refuses it whole.
 */
export function clearManyOps(
  { pkg, entry }: ShownTarget,
  parts: readonly ShownRange[],
  kind: ClearKind,
  session?: ClearSession | null
): ShownOps {
  const part = xmlPartOf(pkg, entry.partName);
  if (!part) return { ops: [] };
  const sheet = sheetIndex(part);
  if (kind !== 'contents' && readSheetProtection(part.root)) return TOO_MANY;
  const values = new Set<string>();
  const masters = new Set<string>();
  if (kind !== 'formats') {
    const locks = sheetLocks(pkg, part, sheet);
    const array = shownArrayIn(part, parts);
    if (array) return { refusal: { code: 'shared-formula', subject: `${entry.name}!${array}` } };
    for (const p of parts)
      for (const cell of storedIn(sheet, p)) {
        if (!isValued(cell.el) || lockedBlank(sheet, locks, cell.row, cell.col)) continue;
        const ref = formatCellRef(cell);
        const child = cellChildBlocker(entry.name, ref, cell.el);
        if (child || rangeMasterBlocker(cell.el)) {
          const box: RangeBox = [cell.row, cell.col, cell.row, cell.col];
          const blocker = clearRangeBlocker(part, entry.name, box) ?? child;
          const subject = `${entry.name}!${ref}`;
          return { refusal: blocker ? refusalOf(blocker) : { code: 'shared-formula', subject } };
        }
        (isSharedMaster(cell.el) ? masters : values).add(ref);
        if (values.size > MAX_FORMAT_NEW_CELLS || masters.size > MAX_RANGE_PIECES) return TOO_MANY;
      }
    const maxOps = session?.maxOps ?? MAX_FORMAT_NEW_CELLS;
    for (const at of waitingIn(sheet, parts, session?.waitingWrites?.(entry.name), locks)) {
      if (values.size + masters.size > maxOps) break;
      const ref = formatCellRef(at);
      if (!masters.has(ref)) values.add(ref);
    }
  }
  const plain = kind === 'contents' ? [] : formattedIn(sheet, parts);
  if (!plain) return TOO_MANY;
  const ops: WorkbookOp[] = [];
  for (const ref of values) {
    const op: WorkbookOp = {
      op: 'setCellValue',
      sheet: entry.name,
      ref,
      value: { type: 'empty' },
    };
    clearing.add(op);
    ops.push(op);
  }
  for (const ref of masters) ops.push(...clearOps(entry.name, ref, 'contents'));
  for (const at of plain)
    ops.push({ op: 'setCellFormatIndex', sheet: entry.name, ref: formatCellRef(at), index: 0 });
  return { ops, skipped: true };
}

/**
 * Why `clearManyOps` refuses to clear the values of `parts` for their number, or why a connected
 * session refuses its ops for `maxOps`, or null, for the snapshot. No cell is read while the parts
 * and the formulas of the sheet are fewer than the limits.
 */
export function clearValuesRefusalOf(
  { pkg, entry }: ShownTarget,
  sheet: SheetIndex,
  parts: readonly ShownRange[],
  session?: ClearSession | null
): EditRefusal | null {
  const maxOps = session?.maxOps ?? Number.POSITIVE_INFINITY;
  const limit = Math.min(MAX_FORMAT_NEW_CELLS, maxOps);
  if (areaOf(parts) <= limit && sheet.formulas <= MAX_RANGE_PIECES) return null;
  const part = xmlPartOf(pkg, entry.partName);
  const locks = part ? sheetLocks(pkg, part, sheet) : null;
  const values = new Set<number>();
  const masters = new Set<number>();
  for (const p of parts)
    for (const cell of storedIn(sheet, p)) {
      if (!isValued(cell.el) || lockedBlank(sheet, locks, cell.row, cell.col)) continue;
      (isSharedMaster(cell.el) ? masters : values).add(cellKey(cell.row, cell.col));
      if (values.size > MAX_FORMAT_NEW_CELLS || masters.size > MAX_RANGE_PIECES)
        return TOO_MANY.refusal;
    }
  if (values.size + masters.size > maxOps) return OVER_OPS;
  for (const { row, col } of waitingIn(sheet, parts, session?.waitingWrites?.(entry.name), locks)) {
    const key = cellKey(row, col);
    if (!masters.has(key)) values.add(key);
    if (values.size + masters.size > maxOps) return OVER_OPS;
  }
  return null;
}

/** Why `clearManyOps` refuses to clear the formats of `parts`, or null, for the snapshot. */
export function clearFormatsRefusalOf(
  sheet: SheetIndex,
  parts: readonly ShownRange[]
): EditRefusal | null {
  if (readSheetProtection(sheet.root)) return TOO_MANY.refusal;
  if (areaOf(parts) <= MAX_FORMAT_NEW_CELLS) return null;
  return formattedIn(sheet, parts) ? null : TOO_MANY.refusal;
}

/** The ops that clear each range, a piece of a larger one, with no value op for a `lockedBlank`. */
export function clearPiecesOps(
  { pkg, entry }: ShownTarget,
  sheet: SheetIndex,
  pieces: readonly GridRange[],
  kind: ClearKind
): WorkbookOp[] {
  const part = xmlPartOf(pkg, entry.partName);
  const locks = part && kind !== 'formats' ? sheetLocks(pkg, part, sheet) : null;
  return pieces.flatMap(({ start, end }) => {
    const [a, b] = [formatCellRef(start), formatCellRef(end)];
    const ops = clearOps(entry.name, a === b ? a : `${a}:${b}`, kind);
    if (a !== b || !lockedBlank(sheet, locks, start.row, start.col)) return ops;
    return ops.filter((op) => op.op !== 'clearValues');
  });
}

/**
 * The ops that clear the shown cells of `parts`, as the paste of a cut clears its source: one
 * clear for each of a few ranges, else one op for each cell.
 */
export function clearRangesOps(target: ShownTarget, parts: readonly ShownRange[]): ShownOps {
  if (parts.reduce((n, p) => n + piecesOf(p), 0) > MAX_RANGE_PIECES)
    return clearManyOps(target, parts, 'all');
  const part = xmlPartOf(target.pkg, target.entry.partName);
  if (!part) return { ops: [] };
  return { ops: clearPiecesOps(target, sheetIndex(part), parts.flatMap(rangesOf), 'all') };
}

/**
 * The ranges of `parts`, which share no cell, for one format command, or the refusal when the
 * format would create more than `MAX_FORMAT_NEW_CELLS` cells. A cell that is stored is not new,
 * so it does not count (`formatRefusalOf`).
 */
export function formatPartsRanges(
  sheet: SheetIndex,
  parts: readonly ShownRange[]
): { readonly ranges: GridRange[] } | { readonly refusal: EditRefusal } {
  let created = areaOf(parts);
  if (created > MAX_FORMAT_NEW_CELLS && created - sheet.cells.size <= MAX_FORMAT_NEW_CELLS)
    for (const p of parts) for (const _ of storedIn(sheet, p)) created -= 1;
  if (created > MAX_FORMAT_NEW_CELLS) return { refusal: { code: 'range-too-large' } };
  return { ranges: parts.flatMap(rangesOf) };
}

/**
 * The first hidden cell of `range` other than its top-left cell that holds a value or a formula, or
 * undefined. A merge keeps only the content of the top-left cell (18.3.1.55), so it would
 * remove this one with no sign in the grid. The walk reads the rows that exist, and the cells of
 * the hidden ones only, unless a column of the range is hidden.
 */
export function hiddenValueIn(sheet: SheetIndex, { start, end }: GridRange): string | undefined {
  const { own } = hiddenLines(sheet);
  const columns = whole([...shownRuns(sheet, 'col', start.col, end.col)], start.col, end.col);
  for (const record of cellRowsBetween(sheet, start.row, end.row) ?? []) {
    const hidden = own.row(record.row);
    if (!hidden && columns) continue;
    for (let i = lowerBoundInt(record.cols, start.col); i < record.byCol.length; i += 1) {
      const cell = record.byCol[i]!;
      if (cell.col > end.col) break;
      if (!isValued(cell.el) || (cell.row === start.row && cell.col === start.col)) continue;
      if (hidden || own.col(cell.col)) return formatCellRef(cell);
    }
  }
  return undefined;
}

/** Ascending indexes as runs of neighbors. */
export function runsOfList(list: readonly number[]): Run[] {
  const out: { first: number; last: number }[] = [];
  for (const i of list) {
    const run = out[out.length - 1];
    if (run && run.last === i - 1) run.last = i;
    else out.push({ first: i, last: i });
  }
  return out;
}
