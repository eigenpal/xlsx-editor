// The preview read of the tables and filters of a sheet (change `workbook-table-editing`, task
// 1.2, work check `table.preview`): for the visible cells, the header captions and stored header
// text, the filter buttons and stored filter criteria, the style regions, the stored formulas
// of calculated columns and totals, and the stored values. It reads the table index of the
// store (`store/workbook/table-index.ts`) and cites its subclauses.
//
// Values (AGENTS.md, "Values"): every value is the value that the file stores, through
// `cellValue`. A calculated column formula or a totals row formula is text. The preview never
// evaluates it, and a totals cell without a stored value shows nothing. The stale flag of
// `cellValue` marks a formula result that the file says is not current, or that an edit can have
// changed.
//
// Ambiguity: a table that shares a cell with another table (`overlaps`) shows no cell, so the
// preview never gives one cell two owners. Filter buttons show only where the index places them
// (`FilterInfo.buttons`).
//
// Work: before it reads a cell, the preview adds up the visible cells of every table, the
// ambiguous ones included, and the visible buttons of the sheet filter. It refuses more than
// `MAX_TABLE_PREVIEW_CELLS`. It looks
// up each visible row of a table once and each visible cell by its cell key. A header caption
// costs one cell lookup for each visible header cell, never a scan of the records. The cell
// index is the one that the grid reads (`sheetIndex`), built once for each sheet part. The
// counters are in `store/workbook/table-work.ts`.

import type { XlsxPackage } from '../store/package/package.ts';
import { xmlPartOf } from '../store/package/package.ts';
import { cellKey, sheetIndex, type SheetIndex } from '../store/workbook/sheet-index.ts';
import { workbookIndex, sheetByName } from '../store/workbook/workbook-index.ts';
import {
  sheetTables,
  tableArea,
  tableCellRegions,
  tableCellStyleName,
  type FilterColumnInfo,
  type FilterCriterion,
  type FilterInfo,
  type SheetTables,
  type StoredTableFormula,
  type TableInfo,
  type TableProblem,
  type TableRange,
  type TableStyleRegion,
  type TotalsRowFunction,
} from '../store/workbook/table-index.ts';
import { countTableWork } from '../store/workbook/table-work.ts';
import { cellValue, sheetStale, type ResolvedValue } from './values.ts';

// Defined as `true` in the package build, so each work probe below is dead code there
// (`store/workbook/table-work.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/**
 * The most cells that one preview reads, over every table and the sheet filter buttons. A
 * viewport is a caller input, not a file value, but a caller can pass the whole grid. A larger
 * request is refused before any cell read, never cut short.
 */
export const MAX_TABLE_PREVIEW_CELLS = 65_536;

/** One visible cell of a table. */
export interface TablePreviewCell {
  /** Zero-based sheet row and column. */
  readonly row: number;
  readonly col: number;
  readonly area: 'header' | 'data' | 'totals';
  /** The style regions, in the order in which they apply (`tableCellRegions`). */
  readonly regions: readonly TableStyleRegion[];
  /** The stored value, or undefined when no cell exists. */
  readonly value?: ResolvedValue;
  /** The cell style name of the area (`tableCellStyleName`). */
  readonly cellStyle?: string;
  /** Header cells: the decoded caption of `x:tableColumn/@name`. */
  readonly caption?: string;
  /** Header cells: whether the stored text equals the caption. */
  readonly captionMatches?: boolean;
  /** Header cells: a filter button shows. */
  readonly filterButton?: boolean;
  /** Header cells: the stored filter criterion of the column, when it has one. */
  readonly criterion?: FilterCriterion;
  /** Data cells of a calculated column: the stored column formula, as text. */
  readonly calculatedFormula?: StoredTableFormula;
  /** Totals cells: the stored function, label and formula. */
  readonly totals?: {
    readonly function: TotalsRowFunction;
    readonly label?: string;
    readonly formula?: StoredTableFormula;
  };
}

/** The preview of one table that meets the viewport. */
export interface TablePreviewTable {
  readonly table: TableInfo;
  /** The visible cells, row by row. Empty for an ambiguous table. */
  readonly cells: readonly TablePreviewCell[];
  /** The table shares a cell with another table, so the preview shows none of its cells. */
  readonly ambiguous: boolean;
}

/** One visible filter button of the sheet filter. */
export interface SheetFilterButton {
  readonly row: number;
  readonly col: number;
  readonly criterion?: FilterCriterion;
}

export type TablePreviewResult =
  | {
      readonly ok: true;
      readonly tables: readonly TablePreviewTable[];
      /** The sheet filter (`x:worksheet/x:autoFilter`), when the sheet has one. */
      readonly sheetFilter?: FilterInfo;
      /** The visible buttons of the sheet filter. */
      readonly sheetButtons: readonly SheetFilterButton[];
      readonly problems: readonly TableProblem[];
    }
  | {
      readonly ok: false;
      readonly reason: 'no-sheet' | 'viewport-too-large' | 'too-many-cells' | 'bad-viewport';
    };

/**
 * @internal Faults for the work check `table.preview`, for tests only. Not on any entry. A shipped
 * build removes each use with the work counters.
 */
const faults = { scanHeaders: false };

/** @internal Sets the faults of the preview for one test. Not on any entry. */
export function tablePreviewTestFaults(next: { readonly scanHeaders: boolean }): void {
  faults.scanHeaders = next.scanHeaders;
}

const clip = (a: TableRange, b: TableRange): TableRange | undefined => {
  const top = Math.max(a[0], b[0]);
  const left = Math.max(a[1], b[1]);
  const bottom = Math.min(a[2], b[2]);
  const right = Math.min(a[3], b[3]);
  return top <= bottom && left <= right ? [top, left, bottom, right] : undefined;
};

const area = (r: TableRange) => (r[2] - r[0] + 1) * (r[3] - r[1] + 1);

/** The text of a stored value for a caption comparison, or undefined for a non-text value. */
function storedText(value: ResolvedValue | undefined): string | undefined {
  if (!value) return undefined;
  return value.value.kind === 'string' ? value.value.text : undefined;
}

/**
 * The filter column of a sheet column: a binary search of the columns, which the index keeps in
 * `@colId` order. No second index is built or kept, so the preview retains nothing per filter.
 */
function filterColumnAt(filter: FilterInfo, col: number): FilterColumnInfo | undefined {
  const range = filter.range;
  if (!range) return undefined;
  const colId = col - range[1];
  const list = filter.columns;
  let lo = 0;
  let hi = list.length - 1;
  while (lo <= hi) {
    if (typeof __XLSX_SHIPPING__ === 'undefined') countTableWork('filterSearchSteps');
    const mid = (lo + hi) >>> 1;
    const id = list[mid]!.colId;
    if (id === colId) return list[mid];
    if (id < colId) lo = mid + 1;
    else hi = mid - 1;
  }
  return undefined;
}

/** Whether the filter of a column shows a button, and its stored criterion. */
function buttonAt(
  filter: FilterInfo | undefined,
  row: number,
  col: number
): { readonly button: boolean; readonly criterion?: FilterCriterion } {
  const b = filter?.buttons;
  if (!filter || !b || row !== b.row || col < b.left || col > b.right) return { button: false };
  const f = filterColumnAt(filter, col);
  if (!f) return { button: true };
  return {
    button: f.showButton && !f.hiddenButton,
    ...(f.criterion !== 'none' ? { criterion: f.criterion } : {}),
  };
}

function previewTable(
  table: TableInfo,
  visible: TableRange,
  read: (row: number, col: number, header: boolean) => ResolvedValue | undefined
): TablePreviewTable {
  const cells: TablePreviewCell[] = [];
  for (let row = visible[0]; row <= visible[2]; row += 1) {
    const where = tableArea(table, row);
    if (!where) continue;
    for (let col = visible[1]; col <= visible[3]; col += 1) {
      if (where === 'header' && typeof __XLSX_SHIPPING__ === 'undefined')
        countTableWork('headerReads');
      const value = read(row, col, where === 'header');
      // The column at offset `i` is the sheet column `left + i` (`TableColumnInfo.col`).
      const column = table.columns[col - table.range[1]];
      const cellStyle = tableCellStyleName(table, column, where);
      const base = {
        row,
        col,
        area: where,
        regions: tableCellRegions(table, row, col),
        ...(value ? { value } : {}),
        ...(cellStyle !== undefined ? { cellStyle } : {}),
      };
      if (!column) {
        cells.push(base);
        continue;
      }
      if (where === 'header') {
        const { button, criterion } = buttonAt(table.filter, row, col);
        cells.push({
          ...base,
          caption: column.name,
          captionMatches: storedText(value) === column.name,
          filterButton: button,
          ...(criterion ? { criterion } : {}),
        });
      } else if (where === 'totals') {
        cells.push({
          ...base,
          totals: {
            function: column.totalsRowFunction,
            ...(column.totalsRowLabel !== undefined && column.totalsRowFunction === 'none'
              ? { label: column.totalsRowLabel }
              : {}),
            ...(column.totalsRowFormula ? { formula: column.totalsRowFormula } : {}),
          },
        });
      } else {
        cells.push({
          ...base,
          ...(column.calculatedFormula ? { calculatedFormula: column.calculatedFormula } : {}),
        });
      }
    }
  }
  return { table, cells, ambiguous: false };
}

/**
 * The preview of the tables and filters of the sheet `sheetName` that meet `viewport`
 * (zero-based `[top, left, bottom, right]`). Refuses a viewport of more than
 * {@link MAX_TABLE_PREVIEW_CELLS} cells, and a preview whose table cells and sheet filter
 * buttons are more than that in total.
 */
export function tablePreview(
  pkg: XlsxPackage,
  sheetName: string,
  viewport: TableRange
): TablePreviewResult {
  const [top, left, bottom, right] = viewport;
  if (
    ![top, left, bottom, right].every((n) => Number.isInteger(n) && n >= 0) ||
    top > bottom ||
    left > right
  )
    return { ok: false, reason: 'bad-viewport' };
  if (area(viewport) > MAX_TABLE_PREVIEW_CELLS) return { ok: false, reason: 'viewport-too-large' };
  const index = workbookIndex(pkg);
  const entry = index ? sheetByName(index, sheetName) : undefined;
  const part = entry?.partName ? xmlPartOf(pkg, entry.partName) : undefined;
  if (!index || !entry?.partName || !part || part.root.kind !== 'worksheet')
    return { ok: false, reason: 'no-sheet' };
  const tables: SheetTables = sheetTables(pkg, entry.partName);

  // The budget, before any cell read.
  if (typeof __XLSX_SHIPPING__ === 'undefined') countTableWork('tableVisits', tables.tables.length);
  // An ambiguous table shows no cell, but its visible cells count, so overlaps cannot add up
  // to more work than the limit.
  const visible = tables.tables.map((t) => clip(t.range, viewport));
  const b = tables.filter?.buttons;
  const buttonSpan =
    b && b.row >= top && b.row <= bottom
      ? clip([b.row, b.left, b.row, b.right], viewport)
      : undefined;
  let budget = buttonSpan ? area(buttonSpan) : 0;
  for (const v of visible) if (v) budget += area(v);
  if (budget > MAX_TABLE_PREVIEW_CELLS) return { ok: false, reason: 'too-many-cells' };

  // The cell index of the grid, requested only when a table cell is visible.
  let cellsIndex: SheetIndex | undefined;
  const stale = sheetStale(index, part.root);
  let lastRow = -1;
  let rowExists = false;
  const read = (row: number, col: number, header: boolean): ResolvedValue | undefined => {
    cellsIndex ??= sheetIndex(part);
    if (row !== lastRow) {
      if (typeof __XLSX_SHIPPING__ === 'undefined') countTableWork('rowLookups');
      lastRow = row;
      rowExists = cellsIndex.rows.has(row);
    }
    if (!rowExists) return undefined;
    if (typeof __XLSX_SHIPPING__ === 'undefined' && header && faults.scanHeaders) {
      // The fault of the work check: scan every record for the header cell.
      for (const key of cellsIndex.order) {
        countTableWork('cellLookups');
        const entry = cellsIndex.cells.get(key)!;
        if (entry.row === row && entry.col === col) return cellValue(pkg, index, entry.el, stale);
      }
      return undefined;
    }
    if (typeof __XLSX_SHIPPING__ === 'undefined') countTableWork('cellLookups');
    const cell = cellsIndex.cells.get(cellKey(row, col));
    return cell ? cellValue(pkg, index, cell.el, stale) : undefined;
  };
  const out: TablePreviewTable[] = [];
  tables.tables.forEach((table, i) => {
    const v = visible[i];
    if (v && table.overlaps) out.push({ table, cells: [], ambiguous: true });
    else if (v) {
      lastRow = -1;
      out.push(previewTable(table, v, read));
    }
  });
  const sheetButtons: SheetFilterButton[] = [];
  if (buttonSpan)
    for (let col = buttonSpan[1]; col <= buttonSpan[3]; col += 1) {
      const { button, criterion } = buttonAt(tables.filter, buttonSpan[0], col);
      if (button)
        sheetButtons.push({ row: buttonSpan[0], col, ...(criterion ? { criterion } : {}) });
    }
  return {
    ok: true,
    tables: out,
    ...(tables.filter ? { sheetFilter: tables.filter } : {}),
    sheetButtons,
    problems: tables.problems,
  };
}
