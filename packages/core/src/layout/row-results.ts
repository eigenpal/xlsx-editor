// The row heights of a set of connected formula results (`formula-result.ts`). The file keeps the
// authored `x:f` and the cached `x:v` (ECMA-376 Part 1, 18.3.1.40 and 18.3.1.96), and the row
// axis of a revision comes from those cached values (`row-axis-delta.ts`). A connected editor can
// show another value for a formula cell. In a cell that wraps its text, that value can take
// another number of lines, so the automatic height of its row (a row with no `x:row/@ht`,
// `CT_Row`, 18.3.1.73; the approximation "Row auto height") changes as it would for the same
// stored value.
//
// The reader names the rows that its results cover and an object for its set of results. Only
// those rows are measured again, with the same rule as a stored value (`rowAutoHeight`, with the
// reader), and only a row in which a wrapped cell takes a result changes. The new sizes go over
// the base row axis (`axisWithSizes`), which shares every block that no changed row is in. The
// base axis, its cache by profile and its record for the next revision stay as they are: the
// patched axis is kept beside the base geometry, for one set of results at a time, so the same
// results give the same geometry object, and the next set measures again.
//
// What does not change: a reader without rows or without a view object, a cell that does not
// wrap, a row with `@ht` or `@hidden`, a sheet with a custom default row height
// (`x:sheetFormatPr/@customHeight`, 18.3.1.81), and a cell inside a merged range. A withheld
// result (null) keeps the stored value. The work is the cells of the covered rows that exist, at
// most `MAX_RESULT_ROWS` rows; a reader that names more rows changes no height.

import type { XlsxPackage } from '../store/package/package.ts';
import type { SheetIndex } from '../store/workbook/sheet-index.ts';
import { sharedStringItems, type WorkbookIndex } from '../store/workbook/workbook-index.ts';
import { axisWithSizes, type AxisChange } from './axis.ts';
import type { FormulaResultReader } from './formula-result.ts';
import { rowSizer, type GridMetrics, type SheetGeometry } from './grid-geometry.ts';
import type { GridProfile } from './metrics.ts';
import { mergedRanges } from './panes.ts';
import { rowAutoHeight } from './row-height.ts';
import type { TextMeasurer } from './text/measurer.ts';
// Defined as `true` in the package build, so each work count below is dead code there
// (`work-probe.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/** The most rows that one set of results measures again: the cells of the largest view. */
export const MAX_RESULT_ROWS = 65_536;

/** The geometry of the last set of results, by base geometry. */
const patched = new WeakMap<SheetGeometry, { view: object; geometry: SheetGeometry }>();

// Work counters for tests: a count is exact on every machine.
let visitedResultRows = 0;
let fittedResultRows = 0;
let resultAxisBuilds = 0;

/**
 * @internal The rows that result heights visited, the rows in which a wrapped cell took a result,
 * and the patched axes built.
 */
export function rowResultsTestRecorder(): {
  readonly visited: number;
  readonly changed: number;
  readonly builds: number;
  reset(): void;
} {
  return {
    get visited() {
      return visitedResultRows;
    },
    get changed() {
      return fittedResultRows;
    },
    get builds() {
      return resultAxisBuilds;
    },
    reset() {
      visitedResultRows = 0;
      fittedResultRows = 0;
      resultAxisBuilds = 0;
    },
  };
}

/** What the heights of the results read, other than the sheet and the base geometry. */
export interface ResultInputs {
  readonly pkg: XlsxPackage;
  readonly index: WorkbookIndex;
  readonly measurer: TextMeasurer;
  readonly profile: GridProfile;
  readonly metrics: GridMetrics;
}

/**
 * The geometry of `base` with the automatic heights of the rows that `read` covers, from the
 * results of their wrapped cells; `base` itself when no row changes or the reader names no rows.
 */
export function geometryWithResults(
  sheet: SheetIndex,
  base: SheetGeometry,
  inputs: ResultInputs,
  read: FormulaResultReader | undefined
): SheetGeometry {
  const rows = read?.rows;
  const view = read?.view;
  if (!read || !rows || !view) return base;
  const hit = patched.get(base);
  if (hit && hit.view === view) return hit.geometry;
  const geometry = build();
  patched.set(base, { view, geometry });
  return geometry;

  function build(): SheetGeometry {
    const top = Math.max(0, Math.ceil(rows!.top));
    const bottom = Math.min(base.rows.count - 1, Math.floor(rows!.bottom));
    if (!(bottom >= top) || bottom - top + 1 > MAX_RESULT_ROWS) return base;
    if (typeof __XLSX_SHIPPING__ === 'undefined') resultAxisBuilds += 1;
    const { pkg, index, measurer, profile, metrics } = inputs;
    const auto = rowAutoHeight(
      pkg,
      index,
      sharedStringItems(pkg, index),
      { measurer, profile, maxDigitWidth: metrics.maxDigitWidth },
      metrics.defaultRowHeight,
      mergedRanges(sheet.root),
      read
    );
    const sizer = rowSizer(sheet.root, metrics, base.columns, auto);
    const changes: AxisChange[] = [];
    for (let r = top; r <= bottom; r += 1) {
      const el = sheet.rows.get(r);
      if (!el) continue;
      if (typeof __XLSX_SHIPPING__ === 'undefined') visitedResultRows += 1;
      const used = auto.resultsUsed;
      const size = sizer.size(el, r);
      // A row in which no wrapped cell took a result keeps its base size, also where the base
      // estimated a height past the measurement budget.
      if (auto.resultsUsed === used) continue;
      changes.push({ index: r, size });
    }
    const rowsAxis = changes.length === 0 ? base.rows : axisWithSizes(base.rows, changes);
    if (rowsAxis === base.rows) return base;
    if (typeof __XLSX_SHIPPING__ === 'undefined') fittedResultRows += changes.length;
    return { columns: base.columns, rows: rowsAxis };
  }
}
