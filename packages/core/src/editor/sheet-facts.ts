// Facts about the cells that exist on a sheet, for scrolling and keyboard moves: the used extent
// and the data edge in each direction. Built from the sheet index (the cells that exist), never
// from a range that the file names, and cached per sheet index revision (AGENTS.md "Security").

import type { GridPoint } from '../contracts/index.ts';
import {
  MAX_COLS,
  MAX_ROWS,
  sheetIndex,
  xmlPartOf,
  type SheetIndex,
  type XlsxPackage,
} from '../store/index.ts';
import { sheetGeometry, type GridMetrics, type SheetLayout } from '../layout/index.ts';
import { columnAxisOf, flag, numberAttr } from '../layout/grid-geometry.ts';
import { visibleRuns, type AxisIndex } from '../layout/axis.ts';
import { frozenPanes, frozenSpan, type FrozenPanes } from '../layout/panes.ts';
import { child } from '../store/package/query.ts';
import type { Element } from '../store/package/tree.ts';
import { indexTree, rowRecordOf, valuedColumnsOf } from '../store/workbook/sheet-index.ts';
import {
  columnRows,
  setHas,
  setNext,
  setPrev,
  setSize,
  type RowSet,
} from '../store/workbook/column-sets.ts';
import { nextShownRow, type RowRule } from './hidden-rows.ts';
import { countWork } from '../store/work-probe.ts';
// Defined as `true` in the package build, so each work probe below is dead code there
// (`work-probe.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/** The valued cells of one row or one column, as positions along it. */
export interface ValuedLine {
  /** The number of valued cells. */
  readonly size: number;
  has(v: number): boolean;
  /** The least position at or after `v`, or undefined. */
  next(v: number): number | undefined;
  /** The greatest position at or before `v`, or undefined. */
  prev(v: number): number | undefined;
}

export interface SheetFacts {
  /** The last row and column that hold a cell, or -1 on an empty sheet. */
  readonly lastRow: number;
  readonly lastCol: number;
  /** The rows of a column that hold a cell. */
  column(col: number): ValuedLine;
  /** The columns of a row that hold a cell. */
  row(row: number): ValuedLine;
}

/** The line of an ascending list. */
function listLine(list: Int32Array): ValuedLine {
  return {
    size: list.length,
    has: (v) => {
      const i = lowerBound(list, v);
      return i < list.length && list[i] === v;
    },
    next: (v) => {
      const i = lowerBound(list, Math.ceil(v));
      return i < list.length ? list[i] : undefined;
    },
    prev: (v) => {
      const i = lowerBound(list, Math.floor(v) + 1);
      return i > 0 ? list[i - 1] : undefined;
    },
  };
}

/** The line of a set of rows. */
function setLine(set: RowSet): ValuedLine {
  return {
    size: setSize(set),
    has: (v) => setHas(set, v),
    next: (v) => setNext(set, v),
    prev: (v) => setPrev(set, v),
  };
}

const NO_CELLS = new Int32Array(0);
const cache = new WeakMap<SheetIndex, SheetFacts>();

/**
 * The facts of a sheet. Over an index that `sheetIndex` made, the bounds come from the summary
 * of its row tree, the columns of a row from its row record, and the rows of a column from the
 * column sets of the index, which each edit updates by its changed rows
 * (`store/workbook/column-sets.ts`). So the cost does not depend on the size of the sheet. Any
 * other index object costs its cells.
 */
export function sheetFacts(sheet: SheetIndex): SheetFacts {
  const hit = cache.get(sheet);
  if (hit) return hit;
  if (typeof __XLSX_SHIPPING__ === 'undefined') countWork('sheetFactsBuilds');
  const rows = indexTree(sheet);
  const columns = rows && valuedColumnsOf(sheet);
  const facts: SheetFacts =
    rows && columns
      ? {
          lastRow: rows.tree?.lastValueRow ?? -1,
          lastCol: rows.tree?.lastValueCol ?? -1,
          column: (col) => setLine(columnRows(columns, col)),
          row: (row) => listLine(rowRecordOf(sheet, row)?.valueCols ?? NO_CELLS),
        }
      : factsOfCells(sheet);
  cache.set(sheet, facts);
  return facts;
}

/** The facts of a sheet with no cells. */
export const NO_FACTS: SheetFacts = {
  lastRow: -1,
  lastCol: -1,
  column: () => listLine(NO_CELLS),
  row: () => listLine(NO_CELLS),
};

/** The facts of any index object, from its cells. */
function factsOfCells(sheet: SheetIndex): SheetFacts {
  const byCol = new Map<number, number[]>();
  const byRow = new Map<number, number[]>();
  let lastRow = -1;
  let lastCol = -1;
  for (const entry of sheet.cells.values()) {
    if (typeof __XLSX_SHIPPING__ === 'undefined') countWork('sheetFactsVisits');
    if (!entry.el.children.some((n) => n.type === 'element')) continue;
    lastRow = Math.max(lastRow, entry.row);
    lastCol = Math.max(lastCol, entry.col);
    let rows = byCol.get(entry.col);
    if (!rows) byCol.set(entry.col, (rows = []));
    rows.push(entry.row);
    let cols = byRow.get(entry.row);
    if (!cols) byRow.set(entry.row, (cols = []));
    cols.push(entry.col);
  }
  const sorted = (m: Map<number, number[]>) =>
    new Map([...m].map(([k, v]) => [k, listLine(Int32Array.from(v).sort())]));
  const rowsOfCol = sorted(byCol);
  const colsOfRow = sorted(byRow);
  const none = listLine(NO_CELLS);
  return {
    lastRow,
    lastCol,
    column: (col) => rowsOfCol.get(col) ?? none,
    row: (row) => colsOfRow.get(row) ?? none,
  };
}

/** An axis of the grid. */
export type LineAxis = 'row' | 'col';

/** The rows and columns that take no space: `@hidden`, or a size of 0. */
export interface HiddenLines {
  row(i: number): boolean;
  col(i: number): boolean;
  /**
   * The first row or column from `i` on (inside the grid) in the direction `dir` that its own
   * record does not hide: `i` itself when it shows. Undefined when none shows to the edge of the
   * grid. A line before a frozen band is not hidden here: `shownFrom` stops at the band. The cost
   * never depends on the lines that it passes: a hidden run is passed in one step.
   */
  next(axis: LineAxis, i: number, dir: 1 | -1): number | undefined;
  /**
   * The first row and column that can show; every line before it is hidden (the lines before a
   * frozen band). A search stops there, so its cost does not depend on the place of the band.
   */
  readonly firstRow?: number;
  readonly firstCol?: number;
  /**
   * The first row and column of the pane that scrolls: the ones after the frozen band
   * (`frozenSpan`), or 0 on an axis with no band. A reveal of this cell scrolls the pane to its
   * start.
   */
  readonly bodyRow?: number;
  readonly bodyCol?: number;
}

/**
 * Any valid metrics: whether a line has a size of 0 does not depend on them (`@hidden`, a
 * `@width` or `@ht` of 0, or a custom default row height of 0), only the other sizes do.
 */
const NOMINAL: GridMetrics = {
  maxDigitWidth: 7,
  pixelsPerInch: 72,
  defaultRowHeight: 15,
  rowScale: 1,
};
const hiddenCache = new WeakMap<SheetIndex, SheetHiddenLines>();
/** The column axis of each `x:cols` element, with the `x:sheetFormatPr` that it was read with. */
interface NominalColumns {
  readonly formatPr: Element | undefined;
  readonly axis: AxisIndex;
  /** The shown columns of the grid, from the first read (`shownColumns`). */
  shown?: readonly LineRun[];
}
const columnCache = new WeakMap<Element, NominalColumns>();

/** Lines next to each other, 0-based and inclusive. */
export interface LineRun {
  readonly first: number;
  readonly last: number;
}

/** The column axis of a worksheet at the nominal metrics, cached per `x:cols` element. */
function nominalColumns(root: Element): NominalColumns {
  const cols = child(root, 'x:cols');
  const formatPr = child(root, 'x:sheetFormatPr');
  const hit = cols && columnCache.get(cols);
  if (hit && hit.formatPr === formatPr) return hit;
  if (typeof __XLSX_SHIPPING__ === 'undefined')
    countWork('hiddenLinesCols', cols?.children.length ?? 0);
  const columns: NominalColumns = { formatPr, axis: columnAxisOf(root, NOMINAL) };
  if (cols) columnCache.set(cols, columns);
  return columns;
}

/**
 * The columns of the grid that no record hides, as ascending runs. They come from the column axis,
 * once for each `x:cols` element, however many ranges and merged ranges a command tests.
 */
export function shownColumns({ root }: SheetIndex): readonly LineRun[] {
  const columns = nominalColumns(root);
  return (columns.shown ??= visibleRuns(columns.axis));
}

/** The index of the first run of an ascending list that ends at `v` or after it. */
export function runFrom(runs: readonly LineRun[], v: number): number {
  let lo = 0;
  let hi = runs.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (runs[mid]!.last < v) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

/** The first line from `i` on in the direction `dir` that a run of an ascending list holds. */
function nextInRuns(runs: readonly LineRun[], i: number, dir: 1 | -1): number | undefined {
  const at = runFrom(runs, i);
  const run = runs[at];
  if (run && run.first <= i) return i;
  return dir > 0 ? run?.first : runs[at - 1]?.last;
}

/**
 * The rule of an index that `sheetIndex` made for a row of size 0, by the rule of
 * `sheetGeometry` at the nominal metrics: `@hidden`, a `@ht` (`CT_Row`, ECMA-376 Part 1,
 * 18.3.1.73) that snaps to 0, or, for a row without either, a custom default row height
 * (`x:sheetFormatPr/@defaultRowHeight` with `@customHeight`, 18.3.1.81) that snaps to 0.
 */
function zeroRows(sheet: SheetIndex): RowRule {
  const ptPerPx = 72 / NOMINAL.pixelsPerInch;
  const snap = (pt: number) => Math.floor((pt / ptPerPx) * NOMINAL.rowScale + 1e-9) * ptPerPx;
  const formatPr = child(sheet.root, 'x:sheetFormatPr');
  const customDefault = flag(formatPr, 'customHeight')
    ? numberAttr(formatPr, 'defaultRowHeight', 0, 409)
    : undefined;
  const byDefault = snap(customDefault ?? NOMINAL.defaultRowHeight) === 0;
  return {
    byDefault,
    hides(el) {
      if (flag(el, 'hidden')) return true;
      const ht = numberAttr(el, 'ht', 0, 409);
      return ht !== undefined ? snap(ht) === 0 : byDefault;
    },
  };
}

/** The hidden lines of a sheet, for the keys and for the edits. */
export interface SheetHiddenLines extends HiddenLines {
  /**
   * The lines that their own record hides: `@hidden`, or a size of 0. A line before a frozen band is
   * not one of them: it is only out of the window, as a line that the user scrolled away is, so an
   * edit of a selection that names it changes it (`shown-cells.ts`).
   */
  readonly own: { row(i: number): boolean; col(i: number): boolean };
}

/**
 * The hidden rows and columns of a sheet, read from its tree, so they hold for the newest
 * revision even before the next layout. Cached per sheet index revision. The rows and columns
 * before a frozen band do not show (`layout/panes.ts`, approximation "Frozen band origin"), so
 * they count as hidden, and the keys skip them. The band is read at the first lookup that needs it:
 * an edit reads `own`, and builds nothing for the keys. Over an index that `sheetIndex` made, a row
 * reads its row record, so a build reads no row; any other index object reads its rows.
 */
export function hiddenLines(sheet: SheetIndex): SheetHiddenLines {
  const hit = hiddenCache.get(sheet);
  if (hit) return hit;
  let own: SheetHiddenLines['own'];
  let nextRow: (i: number, dir: 1 | -1) => number | undefined;
  const index = indexTree(sheet);
  if (index) {
    const { axis } = nominalColumns(sheet.root);
    const rule = zeroRows(sheet);
    const row = (i: number) => {
      const el = rowRecordOf(sheet, i)?.el;
      return el ? rule.hides(el) : rule.byDefault;
    };
    own = { row, col: (i) => axis.sizeOf(i) === 0 };
    nextRow = (i, dir) => nextShownRow(index.tree, rule, i, dir);
  } else {
    if (typeof __XLSX_SHIPPING__ === 'undefined') countWork('hiddenLinesRows', sheet.rows.size);
    const g = sheetGeometry(sheet, NOMINAL);
    own = { row: (i) => g.rows.sizeOf(i) === 0, col: (i) => g.columns.sizeOf(i) === 0 };
    const runs = visibleRuns(g.rows);
    nextRow = (i, dir) => nextInRuns(runs, i, dir);
  }
  let band: FrozenPanes | undefined;
  const first = () => {
    if (band) return band;
    if (typeof __XLSX_SHIPPING__ === 'undefined') countWork('hiddenLinesBuilds');
    return (band = frozenPanes(sheet.root));
  };
  const lines: SheetHiddenLines = {
    row: (i) => i < first().firstRow || own.row(i),
    col: (i) => i < first().firstCol || own.col(i),
    next: (axis, i, dir) =>
      axis === 'row' ? nextRow(i, dir) : nextInRuns(shownColumns(sheet), i, dir),
    get firstRow() {
      return first().firstRow;
    },
    get firstCol() {
      return first().firstCol;
    },
    get bodyRow() {
      return frozenSpan(first(), 'rows').end;
    },
    get bodyCol() {
      return frozenSpan(first(), 'cols').end;
    },
    own,
  };
  hiddenCache.set(sheet, lines);
  return lines;
}

/** The first position in `list` whose value is at least `v`. */
function lowerBound(list: Int32Array, v: number): number {
  let lo = 0;
  let hi = list.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (list[mid]! < v) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

/** No hidden rows or columns. */
export const NONE_HIDDEN: HiddenLines = {
  row: () => false,
  col: () => false,
  next: (_axis, i) => i,
};

/**
 * The first line of `[min, max]` from `i` on in the direction `dir` that shows, or undefined when
 * none does. The limits are the whole axis by default, from the first line that can show: the lines
 * before a frozen band take no part.
 */
export function shownFrom(
  lines: HiddenLines,
  axis: LineAxis,
  i: number,
  dir: 1 | -1,
  min = (axis === 'row' ? lines.firstRow : lines.firstCol) ?? 0,
  max = (axis === 'row' ? MAX_ROWS : MAX_COLS) - 1
): number | undefined {
  const at = dir > 0 ? Math.max(i, min) : Math.min(i, max);
  if (at < min || at > max) return undefined;
  const found = lines.next(axis, at, dir);
  return found === undefined || found < min || found > max ? undefined : found;
}

/**
 * The line of `[min, max]` (as for `shownFrom`) that takes the place of line `i`: `i` itself when
 * it shows, else the first one that shows in the direction `dir`, else the first one back.
 * Undefined when none shows.
 */
export function nearestShown(
  lines: HiddenLines,
  axis: LineAxis,
  i: number,
  dir: 1 | -1 = 1,
  min?: number,
  max?: number
): number | undefined {
  return (
    shownFrom(lines, axis, i, dir, min, max) ??
    shownFrom(lines, axis, i, dir > 0 ? -1 : 1, min, max)
  );
}

/** The hidden lines of the worksheet part `partName` of `pkg`, or none without such a part. */
export function hiddenLinesOf(
  pkg: XlsxPackage | undefined,
  partName: string | undefined
): HiddenLines {
  const part = pkg ? xmlPartOf(pkg, partName) : undefined;
  return part ? hiddenLines(sheetIndex(part)) : NONE_HIDDEN;
}

/**
 * The data edge from `at` in one direction, as a jump with the control key: the end of the run
 * of cells with values that `at` is in, or the start of the next run, or the sheet edge. A
 * hidden row or column (`hidden`) is not part of the run and takes no
 * selection: the run goes on past it, and the jump never stops on it while another line shows. Each
 * search past hidden lines passes a run of them in one step (`HiddenLines.next`).
 */
export function dataEdge(
  facts: SheetFacts,
  at: GridPoint,
  dRow: number,
  dCol: number,
  lines: HiddenLines = NONE_HIDDEN
): GridPoint {
  const vertical = dRow !== 0;
  const axis = vertical ? 'row' : 'col';
  const hidden = vertical ? lines.row : lines.col;
  const valued = vertical ? facts.column(at.col) : facts.row(at.row);
  const pos = vertical ? at.row : at.col;
  const max = (vertical ? MAX_ROWS : MAX_COLS) - 1;
  const dir = (vertical ? dRow : dCol) > 0 ? 1 : -1;
  const set = (v: number): GridPoint =>
    vertical ? { row: v, col: at.col } : { row: at.row, col: v };
  /** The first shown line from `v` on in `d`, inside the sheet, or undefined. */
  const shown = (v: number, d: 1 | -1) =>
    // The row of most steps shows: its own record tells that, with no search of the row tree.
    v >= 0 && v <= max && !hidden(v) ? v : shownFrom(lines, axis, v, d);
  /** The first position of the line from `v` on in `d`, or undefined. */
  const seek = (v: number, d: 1 | -1): number | undefined => {
    // Each step passes one hidden run that holds a valued cell.
    for (let from: number | undefined = v; from !== undefined;) {
      const x = d > 0 ? valued.next(from) : valued.prev(from);
      if (x === undefined || !hidden(x)) return x;
      from = shown(x, d);
    }
    return undefined;
  };
  const edge = () => set(shown(dir > 0 ? max : 0, dir > 0 ? -1 : 1) ?? pos);
  const next = shown(pos + dir, dir as 1 | -1);
  if (next === undefined) return set(pos);
  if (valued.size === 0) return edge();
  if (!hidden(pos) && valued.has(pos) && valued.has(next)) {
    // Walk to the end of the run: values on consecutive shown lines.
    let cur = next;
    for (let k = 0; k < valued.size; k += 1) {
      const after = shown(cur + dir, dir as 1 | -1);
      if (after === undefined || !valued.has(after)) break;
      cur = after;
    }
    return set(cur);
  }
  // The next cell with a value in the direction, or the edge.
  const found = seek(next, dir as 1 | -1);
  return found !== undefined ? set(found) : edge();
}

/**
 * The last cell of the row of `at` that holds content, for the End key, or `at` in a row with
 * none. A hidden column takes no selection, so the last shown cell with content does.
 */
export function rowEnd(
  facts: Pick<SheetFacts, 'row'>,
  at: GridPoint,
  lines: HiddenLines = NONE_HIDDEN
): GridPoint {
  const valued = facts.row(at.row);
  let col = valued.prev(MAX_COLS - 1);
  // Each step passes one hidden cell with content, so the cells of the row bound the search.
  while (col !== undefined && lines.col(col)) col = valued.prev(col - 1);
  return { row: at.row, col: col ?? at.col };
}

/** Rows and columns past the content and the window that the scroll extent adds. */
const EXTRA_ROWS = 100;
const EXTRA_COLS = 20;

/**
 * The size in points that the scroll extent covers: the content, the laid-out window, and the
 * moving corner of the selection, with room past them, clipped to the sheet. The rows and
 * columns before a frozen band do not show, so they take no room (`x:sheetView/@topLeftCell`,
 * ECMA-376 Part 1, 18.3.1.87).
 */
export function scrollExtent(
  layout: SheetLayout,
  facts: { lastRow: number; lastCol: number },
  focus: GridPoint
): { width: number; height: number } {
  const g = layout.geometry;
  let lastRow = 0;
  let lastCol = 0;
  for (const p of layout.panes) {
    for (const r of p.rows) lastRow = Math.max(lastRow, r.index);
    for (const c of p.columns) lastCol = Math.max(lastCol, c.index);
  }
  const rows = Math.min(g.rows.count, Math.max(facts.lastRow, lastRow, focus.row) + 1 + EXTRA_ROWS);
  const cols = Math.min(
    g.columns.count,
    Math.max(facts.lastCol, lastCol, focus.col) + 1 + EXTRA_COLS
  );
  const { firstRow, firstCol } = layout.frozen;
  return {
    width: Math.max(0, g.columns.offsetOf(cols) - g.columns.offsetOf(firstCol)),
    height: Math.max(0, g.rows.offsetOf(rows) - g.rows.offsetOf(firstRow)),
  };
}
