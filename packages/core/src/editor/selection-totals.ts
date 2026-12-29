// The totals of the numbers that a selection shows: the sum, the average, and the count. DOM-free.
//
// - Only a shown cell counts. A row with `x:row/@hidden` (`CT_Row`, ECMA-376 Part 1, 18.3.1.73),
//   which a filter also sets (`x:autoFilter`, `CT_AutoFilter`, 18.3.1.2), and a column with
//   `x:col/@hidden` (`CT_Col`, 18.3.1.13) do not count, and a line of size 0 does not either. A
//   line before a frozen band (`x:sheetView/@topLeftCell`, `CT_SheetView`, 18.3.1.87, with
//   `x:pane`, `CT_Pane`, 18.3.1.66) is only out of the window, as a line that is scrolled away, so
//   it counts. A copy and a clear use the same rule (`hiddenLines(sheet).own`, `shown-cells.ts`).
// - A cell counts once. Ranges of `x:selection/@sqref` (`ST_Sqref`, 18.18.76) can overlap, so the
//   walk reads their union (`unionCover`). A merged range (`x:mergeCell`, `CT_MergeCell`,
//   18.3.1.54) shows its top-left cell only, so a covered cell does not count.
// - Only a number counts: `ST_CellType` `n` (18.18.11). Text that looks like a number, a boolean,
//   and a number that its format shows as a date or a time do not count.
// - The totals are complete, or they are withheld with a reason. A formula result (`x:f`,
//   `CT_CellFormula`, 18.3.1.40) that can be out of date, is not loaded or is not available, or
//   an error value withholds them, so no total mixes current and old values or leaves out a
//   failed one. No formula is evaluated.
// - The sum of the stored numbers is exact. It is 0 for typed amounts that balance, and for
//   computed amounts whose difference is a calculation error below the last place that a total
//   shows. A larger sum that can be only such an error is marked, never hidden (`decimal-sum.ts`).
//
// The walk reads the cells that exist, never the grid that a range names, and stops at
// `MAX_TOTAL_CELLS` steps. A selection of few rows reads only those rows, never the whole sheet.
// The result is kept for one selection of one package revision and one view of a session.

import type { GridSelection } from '../contracts/index.ts';
import {
  attr,
  cellKey,
  sheetIndex,
  xmlPartOf,
  type SheetIndex,
  type WorkbookIndex,
  type XlsxPackage,
} from '../store/index.ts';
import {
  cellFormat,
  cellValue,
  formatCodeOf,
  isDateFormat,
  sheetStale,
  type NumberLocale,
} from '../cascade/index.ts';
import {
  formatGeneral,
  roundDecimal,
  shiftDecimal,
  toDecimal,
} from '../cascade/number-format/digits.ts';
import { isPercentFormat } from '../cascade/number-format/format.ts';
import { selectionRanges } from '../automation/structure-commands.ts';
import { mergedRanges } from '../layout/index.ts';
import { shownFormula } from '../layout/formula-result.ts';
import { mergeAnchoredAt, mergeCoverage, mergesIn } from '../layout/panes.ts';
import type { CellEntry } from '../store/workbook/row-trie.ts';
import { arrayFormulaIn, arrayRangeCount } from '../store/store/cells.ts';
import { columnRows, setNext } from '../store/workbook/column-sets.ts';
import { cellRowsBetween, indexTree, valuedColumnsOf } from '../store/workbook/sheet-index.ts';
import { lowerBoundInt } from '../store/workbook/row-trie.ts';
import { countWork } from '../store/work-probe.ts';
import type { ConnectedReader, ResultGap } from './connected-values.ts';
import { DecimalSum } from './decimal-sum.ts';
import { isMultiRange } from './selection.ts';
import { isSingleSelection } from './decimal-selection.ts';
import { unionCover } from './selection-ranges.ts';
import { hiddenLines, type SheetHiddenLines } from './sheet-facts.ts';
// Defined as `true` in the package build, so each work probe below is dead code there
// (`work-probe.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/**
 * The most steps of one walk: a cell with content, a row, or a column that the walk reads. A
 * larger selection gives `tooMany`, never the total of a part of it.
 */
export const MAX_TOTAL_CELLS = 32_768;

/**
 * The most rows of a selection that the walk reads row by row. A longer selection of few columns
 * reads the row sets of its columns (`valuedColumnsOf`): the first such read of a sheet reads
 * every cell with content, so a short selection never starts it.
 */
const SHORT_ROWS = 4096;

/** The most checks of a cell against the array formula and data table ranges of the sheet. */
const MAX_ARRAY_CHECKS = 1_000_000;

/** The most decimal places that a total shows, so a computed cost keeps a short text. */
const MAX_PLACES = 6;

/** The decimal places that a percentage moves to the left of its decimal point. */
const PERCENT_PLACES = 2;

/**
 * The totals of the shown numbers of a selection, or why they are withheld:
 *
 * - `stale`: a selected formula result can be out of date.
 * - `notLoaded`: a connected session did not load the result of a selected formula.
 * - `incomplete`: a selected formula has no result.
 * - `error`: a selected cell shows an error value.
 * - `tooMany`: the selection holds more cells with content than one walk reads.
 * - `tooLarge`: the sum is past the largest number of a cell.
 *
 * @internal
 */
export type SelectionTotals =
  | {
      readonly kind: 'totals';
      readonly sum: number;
      readonly average: number;
      /** The count of the numbers. */
      readonly count: number;
      /** The decimal places of the most precise number. */
      readonly places: number;
      /** Every number shows as a percentage. */
      readonly percent: boolean;
      /** The sum is not 0, but it can be only the rounding error of the computed numbers. */
      readonly approximate: boolean;
    }
  | {
      readonly kind: 'withheld';
      readonly reason: 'stale' | 'notLoaded' | 'incomplete' | 'error' | 'tooMany' | 'tooLarge';
    };

/** The steps that are left to one walk. */
class Budget {
  #left = MAX_TOTAL_CELLS;
  /** Takes one step, or gives false when none is left. */
  take(): boolean {
    if (typeof __XLSX_SHIPPING__ === 'undefined') countWork('selectionTotalSteps');
    this.#left -= 1;
    return this.#left >= 0;
  }
}

/**
 * The shown cells with content in the union of the ranges, each once, or null past the budget. A
 * long band of the union with fewer columns than rows reads the row sets of its columns, so an
 * empty column of a long sheet costs one step. Any other band reads its rows.
 */
function shownCells(
  sheet: SheetIndex,
  bands: ReturnType<typeof unionCover>['bands'],
  hidden: SheetHiddenLines['own'],
  budget: Budget
): CellEntry[] | null {
  const tree = indexTree(sheet)?.tree;
  const found: CellEntry[] = [];
  if (!tree) return found;
  const rowsOf = (band: (typeof bands)[number]) =>
    Math.max(0, Math.min(band.bottom, tree.lastValueRow) - band.top + 1);
  const short = bands.reduce((sum, band) => sum + rowsOf(band), 0) <= SHORT_ROWS;
  for (const band of bands) {
    const height = rowsOf(band);
    if (height === 0) continue;
    const bottom = band.top + height - 1;
    const runs = band.runs
      .map(([left, right]) => [left, Math.min(right, tree.lastValueCol)] as const)
      .filter(([left, right]) => left <= right);
    const width = runs.reduce((sum, [left, right]) => sum + right - left + 1, 0);
    if (width === 0) continue;
    const columns = short || width >= height ? undefined : valuedColumnsOf(sheet);
    if (columns) {
      for (const [left, right] of runs)
        for (let col = left; col <= right; col += 1) {
          if (!budget.take()) return null;
          if (hidden.col(col)) continue;
          const rows = columnRows(columns, col);
          for (
            let at = setNext(rows, band.top);
            at !== undefined && at <= bottom;
            at = setNext(rows, at + 1)
          ) {
            if (!budget.take()) return null;
            if (hidden.row(at)) continue;
            const cell = sheet.cells.get(cellKey(at, col));
            if (cell) found.push(cell);
          }
        }
      continue;
    }
    for (const record of cellRowsBetween(sheet, band.top, bottom) ?? []) {
      if (!budget.take()) return null;
      if (hidden.row(record.row)) continue;
      const { valueCols, cols, byCol } = record;
      for (const [left, right] of runs) {
        // `cols` also has the cells with no content, so its position runs ahead.
        let at = lowerBoundInt(cols, left);
        for (
          let i = lowerBoundInt(valueCols, left);
          i < valueCols.length && valueCols[i]! <= right;
          i += 1
        ) {
          if (!budget.take()) return null;
          while (cols[at]! < valueCols[i]!) at += 1;
          if (!hidden.col(valueCols[i]!)) found.push(byCol[at]!);
        }
      }
    }
  }
  return found;
}

/**
 * `cells` with the merged ranges read as the grid shows them, or null past the budget: a covered
 * cell goes, and a top-left cell on a hidden line stays when another line of its merged range
 * shows, because the grid then shows its value there.
 */
function withMerges(
  sheet: SheetIndex,
  cover: ReturnType<typeof unionCover>,
  hidden: SheetHiddenLines['own'],
  cells: CellEntry[],
  budget: Budget
): CellEntry[] | null {
  const index = mergedRanges(sheet.root);
  const { bands } = cover;
  const first = bands[0];
  const last = bands[bands.length - 1];
  if (index.ranges.length === 0 || !first || !last) return cells;
  const inside = mergesIn(index, {
    firstRow: first.top,
    lastRow: last.bottom,
    firstCol: Math.min(...bands.map((b) => b.runs[0]![0])),
    lastCol: Math.max(...bands.map((b) => b.runs[b.runs.length - 1]![1])),
  });
  if (inside.length === 0) return cells;
  for (const m of inside) {
    if (!hidden.row(m.firstRow) && !hidden.col(m.firstCol)) continue;
    if (!cover.holds(m.firstRow, m.firstCol)) continue;
    const cell = sheet.cells.get(cellKey(m.firstRow, m.firstCol));
    if (!cell) continue;
    /** Whether a line from `from` to `to` shows, or null past the budget. */
    const shows = (line: (i: number) => boolean, from: number, to: number): boolean | null => {
      for (let i = from; i <= to; i += 1) {
        if (!budget.take()) return null;
        if (!line(i)) return true;
      }
      return false;
    };
    const row = shows(hidden.row, m.firstRow, m.lastRow);
    const col = row === true ? shows(hidden.col, m.firstCol, m.lastCol) : row;
    if (col === null) return null;
    if (col) cells.push(cell);
  }
  const covered = mergeCoverage(inside);
  // The coverage reads the rows in ascending order.
  return cells
    .sort((a, b) => a.row - b.row || a.col - b.col)
    .filter(({ row, col }) => !covered(row, col) || mergeAnchoredAt(index, row, col) !== undefined);
}

/** How the number format of a cell format shows a number. */
type Shown = 'number' | 'percent' | 'date';

const WITHHELD = {
  stale: { kind: 'withheld', reason: 'stale' },
  notLoaded: { kind: 'withheld', reason: 'notLoaded' },
  incomplete: { kind: 'withheld', reason: 'incomplete' },
  error: { kind: 'withheld', reason: 'error' },
  tooMany: { kind: 'withheld', reason: 'tooMany' },
  tooLarge: { kind: 'withheld', reason: 'tooLarge' },
} as const satisfies Record<string, SelectionTotals>;

/** The reasons of the results that are missing: the first one that a selected cell has is shown. */
const GAPS: readonly ResultGap[] = ['stale', 'notLoaded', 'incomplete'];

/**
 * The totals of `selection` on the sheet part `partName`, or null when there is nothing to say: one
 * cell, one merged range, or a selection that shows no number. `resultAt` gives the results of a
 * connected session, as the grid reads them.
 */
export function readSelectionTotals(
  pkg: XlsxPackage,
  index: WorkbookIndex,
  partName: string | undefined,
  selection: GridSelection,
  locale: NumberLocale,
  resultAt?: ConnectedReader
): SelectionTotals | null {
  const part = xmlPartOf(pkg, partName);
  if (!part || (!isMultiRange(selection) && isSingleSelection(part.root, selection))) return null;
  const sheet = sheetIndex(part);
  const hidden = hiddenLines(sheet).own;
  const cover = unionCover(selectionRanges(selection));
  const budget = new Budget();
  const found = shownCells(sheet, cover.bands, hidden, budget);
  const cells = found && withMerges(sheet, cover, hidden, found, budget);
  if (!cells) return WITHHELD.tooMany;
  const stale = sheetStale(index, part.root);
  // A cell of an array formula or a data table holds a result with no `x:f` of its own
  // (`x:f/@ref`, `CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40).
  const arrays = stale || resultAt ? arrayRangeCount(part).all : 0;
  if (arrays * cells.length > MAX_ARRAY_CHECKS) return WITHHELD.tooMany;
  const formats = new Map<string | undefined, Shown>();
  const shownAs = (s: string | undefined): Shown => {
    let shown = formats.get(s);
    if (!shown) {
      const code = formatCodeOf(cellFormat(pkg, index, s).format, locale);
      shown = isDateFormat(code) ? 'date' : isPercentFormat(code) ? 'percent' : 'number';
      formats.set(s, shown);
    }
    return shown;
  };
  const sum = new DecimalSum();
  let count = 0;
  let percents = 0;
  // A formula result that is missing or not current: any one withholds the totals. A selection of
  // such results whose stored values are only text says nothing, as other text does.
  let gap = GAPS.length;
  let gapNumber = false;
  let error = false;
  for (const { row, col, el } of cells) {
    const stored = cellValue(pkg, index, el, stale);
    const read = shownFormula(stored, resultAt, row, col);
    const output =
      arrays > 0 && stale && !read.formula && !!arrayFormulaIn(part, row, col, row, col);
    if (read.stale || output) {
      // In a file, a result that is not out of date is missing only when the cell stores none.
      const why = resultAt ? (resultAt.gap?.(row, col) ?? 'stale') : stale ? 'stale' : 'incomplete';
      gap = Math.min(gap, GAPS.indexOf(why));
      const { kind } = stored.value;
      if (kind === 'number' || kind === 'empty') gapNumber ||= shownAs(attr(el, 's')) !== 'date';
      // No later cell changes the first reason.
      if (gap === 0 && (gapNumber || count > 0)) return WITHHELD.stale;
      continue;
    }
    const { value } = read;
    if (value.kind === 'error') error = true;
    else if (value.kind === 'number') {
      const shown = shownAs(attr(el, 's'));
      if (shown === 'date') continue;
      sum.add(value.value, !read.formula);
      count += 1;
      if (shown === 'percent') percents += 1;
    }
  }
  if (count === 0 && !gapNumber) return null;
  const missing = GAPS[gap];
  if (missing) return WITHHELD[missing];
  if (error) return WITHHELD.error;
  const percent = percents === count;
  const total = sum.total(MAX_PLACES + (percent ? PERCENT_PLACES : 0));
  // A percentage shows 100 times the stored number.
  if (!Number.isFinite(total.sum * (percent ? 100 : 1))) return WITHHELD.tooLarge;
  return {
    kind: 'totals',
    sum: total.sum,
    average: total.sum / count,
    count,
    places: sum.places,
    percent,
    approximate: total.approximate,
  };
}

/** The last result of a package revision, and what it was read from. */
interface Kept {
  readonly partName: string | undefined;
  readonly selection: GridSelection;
  readonly locale: NumberLocale;
  readonly results: object | string | undefined;
  readonly totals: SelectionTotals | null;
}

const kept = new WeakMap<XlsxPackage, Kept>();

/**
 * {@link readSelectionTotals}, kept for the last selection of each package revision: a zoom, a
 * refusal, or an open edit reads no cell again. The results of a connected session change with no
 * new package. They are the same for the same view, and with no view each result has one reason.
 */
export function selectionTotals(
  pkg: XlsxPackage,
  index: WorkbookIndex,
  partName: string | undefined,
  selection: GridSelection,
  locale: NumberLocale,
  resultAt?: ConnectedReader
): SelectionTotals | null {
  const results = resultAt && (resultAt.view ?? resultAt.gap?.(0, 0));
  const keeps = !resultAt || results !== undefined;
  const last = keeps ? kept.get(pkg) : undefined;
  if (
    last &&
    last.partName === partName &&
    last.selection === selection &&
    last.locale === locale &&
    last.results === results
  )
    return last.totals;
  const totals = readSelectionTotals(pkg, index, partName, selection, locale, resultAt);
  if (keeps) kept.set(pkg, { partName, selection, locale, results, totals });
  return totals;
}

/**
 * The text of a total in the number locale, with group separators. It has at most `places` decimal
 * places, and at most `MAX_PLACES`, with no zeros at the end. A number that these places cannot
 * show takes the `General` form.
 */
export function totalText(
  value: number,
  places: number,
  percent: boolean,
  locale: NumberLocale
): string {
  const sign = value < 0 ? '-' : '';
  const unit = percent ? '%' : '';
  const shift = percent ? PERCENT_PLACES : 0;
  const d = shiftDecimal(toDecimal(Math.abs(value)), shift);
  if (!d.digits) return `0${unit}`;
  const wanted = Math.max(0, places - shift);
  const { int, frac } = roundDecimal(d, Math.min(MAX_PLACES, wanted));
  let end = frac.length;
  while (end > 0 && frac[end - 1] === '0') end -= 1;
  // Past the 15 digits of a double, below the last place, or so small that the places cut its
  // first digits.
  if (d.exp > 15 || (!int && end === 0) || (d.exp < -1 && wanted > MAX_PLACES))
    return `${sign}${formatGeneral(Math.abs(value) * 10 ** shift, locale.decimal)}${unit}`;
  // A replacer function: a group separator such as `$` is never read as a pattern.
  const whole = (int || '0').replace(/\B(?=(\d{3})+$)/g, () => locale.group);
  return `${sign}${whole}${end > 0 ? locale.decimal + frac.slice(0, end) : ''}${unit}`;
}
