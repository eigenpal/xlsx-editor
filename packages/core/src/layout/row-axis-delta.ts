// The geometry of a new revision of a worksheet, derived from the geometry of the previous
// revision and its changed rows (change `workbook-action-performance`, task 2.3). A full build
// (`sheetGeometry`) reads every `x:row` of the sheet, and a row without `@ht` costs a lookup of
// its cached height or a measurement. A derivation reads only the rows that the row delta of
// the edit lists (`store/workbook/row-delta.ts`), sets their sizes in the previous row axis
// (`axisWithSizes`), and shares the column axis.
//
// The size of a row (`rowSizer`) reads the row element, `x:sheetFormatPr` (`CT_SheetFormatPr`,
// ECMA-376 Part 1, 18.3.1.81), the column widths of `x:cols` (`CT_Cols`, 18.3.1.17) for wrapped
// text, the merged ranges of `x:mergeCells` (`CT_MergeCells`, 18.3.1.55), the cell formats and
// fonts of the styles part (`x:xf`, `CT_Xf`, 18.8.45; `x:alignment`, `CT_CellAlignment`, 18.8.1;
// `x:font`, `CT_Font`, 18.8.22), the theme, the shared string items (`x:si`, `CT_Rst`, 18.4.8, in
// `x:sst`, `CT_Sst`, 18.4.9), the measurer and the profile. A row
// keeps its size when none of them changed. A row that is hidden (`@hidden`, `CT_Row`,
// 18.3.1.73) has size 0, and a change of `@hidden` is a change of that row.
//
// A new part that keeps the same `x:sheetData` element (`CT_SheetData`, 18.3.1.80), such as a
// new merge, a new column width
// or a new dimension, has the same rows: the axis of those rows serves it when every other input
// is the same. The derivation needs a proof for each input, else it builds the axis in full and
// records why:
// - The delta must verify, with the previous revision still reachable (`RowDeltaMiss`).
// - Neither index has a problem: a problem row is skipped by the index in its own way.
// - The previous revision has an axis in the same profile, from the same styles part, theme,
//   measurer, `x:sheetFormatPr`, `x:cols` and `x:mergeCells`. A new font, a cell format that
//   writes a new styles part, a new column width or a new merge rebuilds. A changed cell format
//   index (`@s`) in a row is a change of that row.
// - The shared string items are the same list, or the list of an append to it, and no row that
//   the previous axis measured names an item past the end of the earlier list
//   (`itemListExtends`).
// - When every changed row keeps its segment (`axisKeepsSizes`), the previous row axis serves as
//   it is, exact or not: no sum changes. Else every size is exact (`exactSize`: a multiple of
//   1/1024 point), so the sums of the new axis equal those of a full build exactly
//   (`axisIsExact`). A snapped size is a whole number of pixels: exact at 72 pixels per inch (the
//   print and screen profiles) and at the editor zooms whose pixel is a binary fraction of a
//   point (50, 75, 100, 150 and 200 percent, at 96 pixels per inch for zoom 1). At another zoom,
//   such as 125 percent, a change of a row size builds in full.
// - Wrapped text stays under `WRAP_MEASURE_BUDGET_CHARS`: the previous build measured below the
//   budget, and the units of the changed rows keep the sum below it. Every wrapped cell then has
//   its measured height, which does not depend on the text before it. The sum is an upper bound:
//   a derivation adds the units of the changed rows and subtracts none, and a full build sets it
//   exactly again.
//
// A record holds weak references only: no revision, styles part, item list or measurer stays in
// memory for it. It keeps the geometry of its revision, which the cache of the layout keeps too.

import type { Element } from '../store/package/tree.ts';
import { child } from '../store/package/query.ts';
import type { XlsxPackage } from '../store/package/package.ts';
import type { SheetIndex } from '../store/workbook/sheet-index.ts';
import { rowDeltaOfSheetData } from '../store/workbook/row-delta.ts';
import { itemListExtends } from '../store/workbook/shared-string-list.ts';
import {
  sharedStringItems,
  styleLists,
  type WorkbookIndex,
} from '../store/workbook/workbook-index.ts';
import { countWork } from '../store/work-probe.ts';
import { workbookTheme } from '../cascade/index.ts';
import { axisIsExact, axisKeepsSizes, axisWithSizes, exactSize, type AxisChange } from './axis.ts';
import { rowSizer, sheetGeometry, type GridMetrics, type SheetGeometry } from './grid-geometry.ts';
import type { GridProfile } from './metrics.ts';
import { rowAutoHeight, WRAP_MEASURE_BUDGET_CHARS } from './row-height.ts';
import { mergedRanges } from './panes.ts';
import type { TextMeasurer } from './text/measurer.ts';
// Defined as `true` in the package build, so each work probe below is dead code there
// (`work-probe.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/** Why a row axis was built in full and not derived. */
export type RowAxisRebuild =
  /** No typed update point recorded the rows of the part: the first layout of a revision. */
  | 'no-record'
  /** The previous revision was released. */
  | 'released'
  /** The record of changed rows does not match the two `x:sheetData` elements. */
  | 'not-verified'
  /** An index has a problem. */
  | 'problems'
  /** The previous revision has no axis to derive from. */
  | 'no-previous-axis'
  /** No axis of the previous revision has this profile or these grid metrics. */
  | 'profile'
  /** The styles part, the theme or the measurer changed. */
  | 'styles'
  | 'theme'
  | 'measurer'
  /** `x:sheetFormatPr`, `x:cols` or `x:mergeCells` changed. */
  | 'format'
  | 'columns'
  | 'merges'
  /** The shared string items changed other than by an append that no measured row reads. */
  | 'shared-strings'
  /** A size of the axis is not exact (`exactSize`): a zoom whose pixel is no binary fraction. */
  | 'inexact'
  /** The wrapped text could reach the measurement budget. */
  | 'wrap-budget';

/** What the row axis of one revision read. */
interface RowAxisRecord {
  readonly geometry: SheetGeometry;
  /** The profile and the grid metrics, as the layout keys its cache. */
  readonly key: string;
  readonly styles: WeakRef<object>;
  readonly theme: WeakRef<object>;
  readonly measurer: WeakRef<object>;
  readonly items: WeakRef<readonly Element[]>;
  readonly formatPr: WeakRef<Element> | undefined;
  readonly cols: WeakRef<Element> | undefined;
  readonly mergeCells: WeakRef<Element> | undefined;
  /** Whether the index of the revision had no problem. */
  readonly clean: boolean;
  /** An upper bound of the units of wrapped text that a full build would measure. */
  readonly wrapUnits: number;
  /** The greatest shared string index that a measured row names, or -1. */
  readonly maxItem: number;
}

/** The records of the axes of each `x:sheetData`, at most `RECORDS` (one for each profile). */
const records = new WeakMap<Element, RowAxisRecord[]>();
const RECORDS = 4;

const refOf = <T extends object>(v: T | undefined): WeakRef<T> | undefined =>
  v === undefined ? undefined : new WeakRef(v);
const same = <T extends object>(ref: WeakRef<T> | undefined, v: T | undefined): boolean =>
  ref === undefined ? v === undefined : v !== undefined && ref.deref() === v;

// The reasons of the full builds, for tests. A shipped build removes each update.
const rebuilds = new Map<RowAxisRebuild, number>();

/** @internal The reasons of the full builds of a row axis, by count. Not on any entry. */
export function rowAxisTestRecorder(): {
  readonly rebuilds: ReadonlyMap<RowAxisRebuild, number>;
  reset(): void;
} {
  return {
    get rebuilds() {
      return new Map(rebuilds);
    },
    reset() {
      rebuilds.clear();
    },
  };
}

/** What one geometry reads, other than the sheet. */
export interface GeometryInputs {
  readonly pkg: XlsxPackage;
  readonly index: WorkbookIndex;
  readonly measurer: TextMeasurer;
  readonly profile: GridProfile;
  readonly metrics: GridMetrics;
  /** The profile and the grid metrics, as the layout keys its cache. */
  readonly key: string;
}

/**
 * The geometry of `sheet`: derived from the previous revision when every input is proven
 * unchanged, else built in full. Both give the same answers.
 */
export function sheetGeometryOf(sheet: SheetIndex, inputs: GeometryInputs): SheetGeometry {
  const { pkg, index, measurer, profile, metrics, key } = inputs;
  const items = sharedStringItems(pkg, index);
  const styles = styleLists(pkg, index);
  const theme = workbookTheme(pkg, index);
  const root = sheet.root;
  const formatPr = child(root, 'x:sheetFormatPr');
  const cols = child(root, 'x:cols');
  const mergeCells = child(root, 'x:mergeCells');
  const merges = mergedRanges(root);
  const auto = () =>
    rowAutoHeight(
      pkg,
      index,
      items,
      { measurer, profile, maxDigitWidth: metrics.maxDigitWidth },
      metrics.defaultRowHeight,
      merges
    );
  const sheetData = sheet.sheetData;
  let geometry: SheetGeometry | undefined;
  let wrapUnits = 0;
  let maxItem = -1;
  let reason: RowAxisRebuild = 'no-record';
  if (sheetData) {
    const found = derive();
    if (typeof found === 'string') reason = found;
    else ({ geometry, wrapUnits, maxItem } = found);
  }
  if (!geometry) {
    const autoHeight = auto();
    geometry = sheetGeometry(sheet, metrics, autoHeight);
    wrapUnits = autoHeight.measured;
    maxItem = autoHeight.maxItemIndex;
    if (typeof __XLSX_SHIPPING__ === 'undefined') {
      countWork('rowAxisBuilds');
      if (reason !== 'no-record') countWork('rowAxisFallbacks');
      rebuilds.set(reason, (rebuilds.get(reason) ?? 0) + 1);
    }
  }
  if (sheetData) {
    const list = (records.get(sheetData) ?? []).filter((r) => r.key !== key);
    list.push({
      geometry,
      key,
      styles: new WeakRef(styles),
      theme: new WeakRef(theme),
      measurer: new WeakRef(measurer),
      items: new WeakRef(items),
      formatPr: refOf(formatPr),
      cols: refOf(cols),
      mergeCells: refOf(mergeCells),
      clean: sheet.problems.length === 0,
      wrapUnits,
      maxItem,
    });
    records.set(sheetData, list.slice(-RECORDS));
  }
  return geometry;

  /** The first input that `record` read and that changed, or undefined when none did. */
  function changed(record: RowAxisRecord): RowAxisRebuild | undefined {
    if (!record.clean) return 'problems';
    if (!same(record.styles, styles)) return 'styles';
    if (!same(record.theme, theme)) return 'theme';
    if (!same(record.measurer, measurer)) return 'measurer';
    if (!same(record.formatPr, formatPr)) return 'format';
    if (!same(record.cols, cols)) return 'columns';
    if (!same(record.mergeCells, mergeCells)) return 'merges';
    // The same list serves every row. A list of an append serves the rows that name an item
    // of the earlier list only: a row that named a missing item could now read a new one.
    const before = record.items.deref();
    if (!before) return 'shared-strings';
    if (items !== before && (!itemListExtends(items, before) || record.maxItem >= before.length))
      return 'shared-strings';
    return undefined;
  }

  function derive():
    { geometry: SheetGeometry; wrapUnits: number; maxItem: number } | RowAxisRebuild {
    if (sheet.problems.length > 0) return 'problems';
    // A new part with the same `x:sheetData`, such as a new merge or a new column width: the
    // rows are the same, so the axis of the same rows serves when no other input changed.
    const own = records.get(sheetData!)?.find((r) => r.key === key);
    if (own) {
      const why = changed(own);
      if (why) return why;
      if (typeof __XLSX_SHIPPING__ === 'undefined') countWork('rowAxisDeltas');
      return { geometry: own.geometry, wrapUnits: own.wrapUnits, maxItem: own.maxItem };
    }
    const delta = rowDeltaOfSheetData(sheetData!);
    if ('miss' in delta) return delta.miss;
    const list = records.get(delta.previousSheetData);
    if (!list) return 'no-previous-axis';
    const prev = list.find((r) => r.key === key);
    if (!prev) return 'profile';
    const why = changed(prev);
    if (why) return why;
    const rows = prev.geometry.rows;
    const autoHeight = auto();
    const sizer = rowSizer(root, metrics, prev.geometry.columns, autoHeight);
    if (sizer.defaultRow !== rows.defaultSize) return 'format';
    const changes: AxisChange[] = [];
    for (const c of delta.changes)
      changes.push({
        index: c.row - 1,
        size: c.after ? sizer.size(c.after, c.row - 1) : undefined,
      });
    const units = prev.wrapUnits + autoHeight.measured;
    if (units > WRAP_MEASURE_BUDGET_CHARS) return 'wrap-budget';
    // Every changed row keeps its segment: the previous axis serves, exact or not. A change of a
    // size needs exact sums, so on another axis it builds in full.
    const kept = axisKeepsSizes(rows, changes);
    if (!kept && !axisIsExact(rows)) return 'inexact';
    if (!kept && changes.some((c) => c.size !== undefined && !exactSize(c.size))) return 'inexact';
    if (typeof __XLSX_SHIPPING__ === 'undefined') countWork('rowAxisDeltas');
    return {
      geometry: {
        columns: prev.geometry.columns,
        rows: kept ? rows : axisWithSizes(rows, changes),
      },
      wrapUnits: units,
      maxItem: Math.max(prev.maxItem, autoHeight.maxItemIndex),
    };
  }
}
