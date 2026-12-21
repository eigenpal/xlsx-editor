// The queries of one cell of the table and filter index (`table-index.ts`): its table, its area,
// its table style regions in the order of ECMA-376 Part 1, 18.8.41, and its cell style name.
//
// The standard does not order the table and column differential formats against the table
// style regions or against the format of the cell. The index reports them separately and
// claims no order for them.

import type { SheetTables, TableColumnInfo, TableInfo, TableStyleRegion } from './table-types.ts';

/**
 * The table of `tables` that holds the zero-based cell, or undefined. A cell that two tables
 * share has no unique owner, so it gives undefined too.
 */
export function tableAt(tables: SheetTables, row: number, col: number): TableInfo | undefined {
  let found: TableInfo | undefined;
  for (const t of tables.tables) {
    const [top, left, bottom, right] = t.range;
    if (row < top || row > bottom || col < left || col > right) continue;
    if (found) return undefined;
    found = t;
  }
  return found;
}

/** The area of a table that a row is in. */
export function tableArea(table: TableInfo, row: number): 'header' | 'data' | 'totals' | undefined {
  const within = (r: readonly [number, number] | undefined) => r && row >= r[0] && row <= r[1];
  if (within(table.headerRows)) return 'header';
  if (within(table.totalsRows)) return 'totals';
  if (within(table.dataRows)) return 'data';
  return undefined;
}

/** Whether an offset falls in the first band of a stripe pair of band sizes `bands`. */
const firstBand = (offset: number, bands: readonly [number, number]): boolean =>
  offset % (bands[0] + bands[1]) < bands[0];

/**
 * The table style regions of the zero-based cell, in the order in which they apply (18.8.41):
 * a later region wins. Empty for a cell outside the table.
 *
 * - The header and total regions are the header and totals rows, and their first and last
 *   cells are the cells of the first and last column (the "Table Regions" figure of 18.18.77).
 * - The first and last column regions cover the whole column, and apply only when
 *   `x:tableStyleInfo` shows them (18.5.1.5).
 * - Row stripes count from the first data row and cover the data rows (the figure of
 *   18.18.77). Column stripes count from the first column. The standard does not say whether a
 *   column stripe covers the header and totals rows, so the index puts it on data rows only.
 *   Each stripe shows only when `x:tableStyleInfo` shows it.
 */
export function tableCellRegions(table: TableInfo, row: number, col: number): TableStyleRegion[] {
  const [top, left, bottom, right] = table.range;
  if (row < top || row > bottom || col < left || col > right) return [];
  const style = table.style;
  const area = tableArea(table, row);
  const out: TableStyleRegion[] = ['wholeTable'];
  if (area === 'data' && style) {
    if (style.showColumnStripes)
      out.push(
        firstBand(col - left, style.columnBands) ? 'firstColumnStripe' : 'secondColumnStripe'
      );
    if (style.showRowStripes && table.dataRows)
      out.push(
        firstBand(row - table.dataRows[0], style.rowBands) ? 'firstRowStripe' : 'secondRowStripe'
      );
  }
  if (style?.showLastColumn && col === right) out.push('lastColumn');
  if (style?.showFirstColumn && col === left) out.push('firstColumn');
  if (area === 'header') out.push('headerRow');
  if (area === 'totals') out.push('totalRow');
  if (area === 'header' && col === left) out.push('firstHeaderCell');
  if (area === 'header' && col === right) out.push('lastHeaderCell');
  if (area === 'totals' && col === left) out.push('firstTotalCell');
  if (area === 'totals' && col === right) out.push('lastTotalCell');
  return out;
}

/**
 * The cell style name that applies to an area of a table column, or of a table cell without a
 * column: the column name has precedence over the table name (ECMA-376 Part 1, 18.5.1.3). A name
 * that names no cell style of the workbook does not apply, and the table style applies instead
 * (18.5.1.2). Undefined when no name applies.
 */
export function tableCellStyleName(
  table: TableInfo,
  column: TableColumnInfo | undefined,
  area: 'header' | 'data' | 'totals'
): string | undefined {
  return column ? column.appliedCellStyle[area] : table.appliedCellStyle[area];
}
