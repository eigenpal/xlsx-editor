// The types of the table and filter index (`table-index.ts`), with the table style regions of
// ECMA-376 Part 1, 18.18.77 and their order of 18.8.41. The header of `table-index.ts` cites the
// elements and schema types that each field reads.

import { countTableWork } from './table-work.ts';

/**
 * The relationship type of a Table Definition part in the Transitional form (ECMA-376 Part 4,
 * 10.2.21). Part 1, 12.3.21 gives the Strict form, which the engine does not read.
 */
export const TABLE_REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/table';

/** The content type of a Table Definition part (ECMA-376 Part 1, 12.3.21), in lower case. */
export const TABLE_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml';

// Defined as `true` in the package build, so the work probe below is dead code there
// (`table-work.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

const isTypeSpace = (c: number) => c === 32 || c === 9 || c === 10 || c === 13;

/**
 * Whether a content type text is `TABLE_CONTENT_TYPE`, without regard to ASCII case or outer
 * whitespace, as the main part check reads a content type (`package/main-part-type.ts`). The
 * length is checked before any character is compared, and nothing is copied: a type of another
 * length costs the reads of its outer whitespace only.
 */
export function isTableContentType(type: string): boolean {
  if (typeof __XLSX_SHIPPING__ === 'undefined') countTableWork('contentTypeChecks');
  let a = 0;
  let b = type.length;
  while (a < b && isTypeSpace(type.charCodeAt(a))) a += 1;
  while (b > a && isTypeSpace(type.charCodeAt(b - 1))) b -= 1;
  if (b - a !== TABLE_CONTENT_TYPE.length) return false;
  for (let k = 0; k < TABLE_CONTENT_TYPE.length; k += 1) {
    const c = type.charCodeAt(a + k);
    const folded = c >= 65 && c <= 90 ? c + 32 : c;
    if (folded !== TABLE_CONTENT_TYPE.charCodeAt(k)) return false;
  }
  return true;
}

/**
 * A content type test for one build or one scope: each distinct type text is checked once. Many
 * parts often share one `Default` content type, so a build does not check the same text again for
 * each part, whatever its length or padding.
 */
export function tableContentTypeTest(): (type: string | undefined) => boolean {
  const seen = new Map<string, boolean>();
  return (type) => {
    if (type === undefined) return false;
    let known = seen.get(type);
    if (known === undefined) {
      known = isTableContentType(type);
      seen.set(type, known);
    }
    return known;
  };
}

/** Zero-based `[top, left, bottom, right]`, as `RangeBox` of the store. */
export type TableRange = readonly [top: number, left: number, bottom: number, right: number];

/** `ST_TotalsRowFunction` (ECMA-376 Part 1, 18.18.83). */
export type TotalsRowFunction =
  'none' | 'sum' | 'min' | 'max' | 'average' | 'count' | 'countNums' | 'stdDev' | 'var' | 'custom';

/** The table regions of `ST_TableStyleType` (ECMA-376 Part 1, 18.18.77). */
export type TableStyleRegion =
  | 'wholeTable'
  | 'firstColumnStripe'
  | 'secondColumnStripe'
  | 'firstRowStripe'
  | 'secondRowStripe'
  | 'lastColumn'
  | 'firstColumn'
  | 'headerRow'
  | 'totalRow'
  | 'firstHeaderCell'
  | 'lastHeaderCell'
  | 'firstTotalCell'
  | 'lastTotalCell';

/**
 * The order in which the table style elements apply, first to last: a later region "wins" over
 * an earlier one (ECMA-376 Part 1, 18.8.41, "Table Style Element Order").
 */
export const TABLE_STYLE_ORDER: readonly TableStyleRegion[] = Object.freeze([
  'wholeTable',
  'firstColumnStripe',
  'secondColumnStripe',
  'firstRowStripe',
  'secondRowStripe',
  'lastColumn',
  'firstColumn',
  'headerRow',
  'totalRow',
  'firstHeaderCell',
  'lastHeaderCell',
  'firstTotalCell',
  'lastTotalCell',
]);

/** A stored formula of a table column (`CT_TableFormula`). Text only: never evaluated. */
export interface StoredTableFormula {
  readonly text: string;
  /** `@array` (default false). */
  readonly array: boolean;
}

/** The three areas of a table that carry a differential format or a cell style name. */
export interface TableAreaValues<T> {
  readonly header?: T;
  readonly data?: T;
  readonly totals?: T;
}

/** One `x:tableColumn`. */
export interface TableColumnInfo {
  /** `@id`, unique in the table. Undefined when absent or invalid (problem `bad-id`). */
  readonly id: number | undefined;
  /** `@name`: the header caption, with its `ST_Xstring` escapes decoded. */
  readonly name: string;
  /** The zero-based sheet column. */
  readonly col: number;
  readonly calculatedFormula?: StoredTableFormula;
  readonly totalsRowFunction: TotalsRowFunction;
  readonly totalsRowFormula?: StoredTableFormula;
  readonly totalsRowLabel?: string;
  /** `@headerRowDxfId`, `@dataDxfId` and `@totalsRowDxfId`. */
  readonly dxf: TableAreaValues<number>;
  /** `@headerRowCellStyle`, `@dataCellStyle` and `@totalsRowCellStyle`, as stored. */
  readonly cellStyle: TableAreaValues<string>;
  /**
   * The cell style name that applies to each area: the column name when it names a cell style
   * of the workbook, the table name when the column has none and the table name resolves, and
   * no name otherwise, so the table style applies (18.5.1.2 and 18.5.1.3).
   */
  readonly appliedCellStyle: TableAreaValues<string>;
  /** Whether the column has an `x:extLst`, kept unread. */
  readonly extensions: boolean;
}

/** The criterion element of one `x:filterColumn` (the choice of `CT_FilterColumn`). */
export type FilterCriterion =
  | 'values'
  | 'top10'
  | 'custom'
  | 'dynamic'
  | 'color'
  | 'icon'
  | 'extension'
  | 'none'
  /** An element that the choice does not hold, or more than one element. */
  | 'unknown';

/** One `x:filterColumn`. */
export interface FilterColumnInfo {
  /** `@colId`: the zero-based offset from the left of the filter range. */
  readonly colId: number;
  /** The zero-based sheet column, or undefined when `@colId` is outside the filter range. */
  readonly col: number | undefined;
  readonly criterion: FilterCriterion;
  /** `@showButton` (default true). */
  readonly showButton: boolean;
  /** `@hiddenButton` (default false). */
  readonly hiddenButton: boolean;
}

/** `x:sortState`. */
export interface SortInfo {
  readonly range: TableRange | undefined;
  /** The `x:sortCondition` elements that exist (at most 64 in the schema). */
  readonly conditions: number;
  readonly columnSort: boolean;
  readonly caseSensitive: boolean;
}

/** Who owns a filter: the worksheet, or one table of it. */
export type FilterOwner =
  { readonly kind: 'sheet' } | { readonly kind: 'table'; readonly partName: string };

/** One `x:autoFilter`, of the sheet or of a table. */
export interface FilterInfo {
  readonly owner: FilterOwner;
  /** `@ref`, or undefined when it is absent or invalid (problem `bad-filter-ref`). */
  readonly range: TableRange | undefined;
  readonly columns: readonly FilterColumnInfo[];
  /**
   * The cells that carry the filter buttons: the top row of the range and its columns. Absent
   * when the range is absent or invalid, when a table filter is outside its table or not on its
   * header row, and when a sheet filter meets a table or two tables overlap. A column of a
   * `x:filterColumn` with `@hiddenButton` or without `@showButton` has no button.
   */
  readonly buttons?: { readonly row: number; readonly left: number; readonly right: number };
  /** The `x:sortState` inside the filter. */
  readonly sort?: SortInfo;
  readonly extensions: boolean;
}

/** `x:tableStyleInfo`, with what the workbook defines for its style. */
export interface TableStyleInfo {
  readonly name?: string;
  readonly showFirstColumn: boolean;
  readonly showLastColumn: boolean;
  readonly showRowStripes: boolean;
  readonly showColumnStripes: boolean;
  /**
   * `workbook`: an `x:tableStyle` of the workbook has the name. `implied`: no style of the
   * workbook has it, so it is a style with implied elements or it is unknown (18.5.1.5 then
   * asks for the default style). `none`: no name.
   */
  readonly source: 'workbook' | 'implied' | 'none';
  /** The band sizes of the first and second row stripe, at least 1. */
  readonly rowBands: readonly [number, number];
  /** The band sizes of the first and second column stripe, at least 1. */
  readonly columnBands: readonly [number, number];
}

/** One table of a sheet. */
export interface TableInfo {
  readonly partName: string;
  /** The relationship id of the sheet that names the part. */
  readonly relId: string;
  /** `@id`. Undefined when absent, invalid or 0 (problem `bad-id`). */
  readonly id: number | undefined;
  /** `@name` and `@displayName`, with their `ST_Xstring` escapes decoded. */
  readonly name?: string;
  readonly displayName: string;
  /** `@comment`, decoded. */
  readonly comment?: string;
  /** `@tableType` (`ST_TableType`, 18.18.78; default `worksheet`). */
  readonly tableType: 'worksheet' | 'queryTable' | 'xml';
  readonly range: TableRange;
  readonly headerRowCount: number;
  readonly totalsRowCount: number;
  /** `@totalsRowShown` (default true): whether the totals row ever showed. */
  readonly totalsRowShown: boolean;
  readonly insertRow: boolean;
  /** The zero-based sheet rows of the header, the data and the totals, when each exists. */
  readonly headerRows?: readonly [first: number, last: number];
  readonly dataRows?: readonly [first: number, last: number];
  readonly totalsRows?: readonly [first: number, last: number];
  readonly columns: readonly TableColumnInfo[];
  readonly filter?: FilterInfo;
  /** `x:table/x:sortState`. */
  readonly sort?: SortInfo;
  readonly style?: TableStyleInfo;
  /** The table differential formats of the areas and of the borders. */
  readonly dxf: TableAreaValues<number> & {
    readonly headerBorder?: number;
    readonly tableBorder?: number;
    readonly totalsBorder?: number;
  };
  /** The table cell style names, as stored. */
  readonly cellStyle: TableAreaValues<string>;
  /** The table cell style names that name a cell style of the workbook. */
  readonly appliedCellStyle: TableAreaValues<string>;
  /** Whether `x:table` has an `x:extLst`, kept unread. */
  readonly extensions: boolean;
  /**
   * Whether the range meets the range of another table of the sheet. The owner of each shared
   * cell is then ambiguous, and the preview shows no cell of either table.
   */
  readonly overlaps: boolean;
}

/** Why a table or a filter of a sheet cannot be trusted as indexed. */
export type TableProblemCode =
  /** The relationship names no part of the package. */
  | 'missing-part'
  /**
   * Two `Relationship` elements of the sheet relationship part have the id that a `x:tablePart`
   * names (ECMA-376 Part 2, 6.5.3.4). Neither target is read, even when one target is invalid.
   */
  | 'duplicate-relationship-id'
  /** The relationship is external. */
  | 'external-target'
  /** The relationship is not of the table type. */
  | 'not-a-table-relationship'
  /** The part does not have the content type of a table part. */
  | 'wrong-content-type'
  /** Two `x:tablePart` elements name one part. */
  | 'duplicate-table-part'
  /** The part does not parse, passes a limit, or has no `x:table` root. */
  | 'unreadable-part'
  /** The part has more `x:tablePart` elements than the index reads (`MAX_SHEET_TABLES`). */
  | 'too-many-tables'
  /** `@ref` or `@displayName` is missing or invalid. */
  | 'bad-table'
  /** A table or column `@id` is missing or invalid, or a table `@id` is 0. */
  | 'bad-id'
  /**
   * `@displayName` does not hold the restrictions of a defined name (18.5.1.2, 18.17.2.5): it has
   * a character outside the name grammar, such as a space, is `TRUE` or `FALSE`, or is a cell
   * reference of the grid such as `A1` (18.17.5.1). The table is kept.
   */
  | 'bad-display-name'
  /** `@name` does not hold the restrictions of `@displayName` (18.5.1.2). The table is kept. */
  | 'bad-programmatic-name'
  /** A column has no `@name`. */
  | 'bad-column-name'
  /** Two tables of one sheet have one `@name` (18.5.1.2). */
  | 'duplicate-programmatic-name'
  /** A cell style name of the table or a column names no cell style of the workbook. */
  | 'unknown-cell-style'
  /** A number or boolean attribute does not hold its schema type; its default applies. */
  | 'bad-attribute'
  /** The header and totals rows do not fit in `@ref`. */
  | 'bad-row-counts'
  /** The number of `x:tableColumn` elements differs from the width of `@ref`. */
  | 'column-count'
  | 'duplicate-column-id'
  | 'duplicate-column-name'
  /** Two tables of the workbook have one `@id`. */
  | 'duplicate-table-id'
  /** Two tables of the workbook have one display name (no case). */
  | 'duplicate-table-name'
  /** A table display name is a defined name of the workbook too (no case, 18.5.1.2). */
  | 'table-name-is-defined-name'
  | 'overlapping-tables'
  /** The sheet filter range meets a table. */
  | 'sheet-filter-meets-table'
  /** A table filter range is not inside its table. */
  | 'filter-outside-table'
  /** A filter `@ref` is absent or is not one area. */
  | 'bad-filter-ref'
  /** A table filter does not start on the header row, or the table has no header row. */
  | 'filter-not-on-header'
  /** A filter column holds an element that `CT_FilterColumn` does not hold. */
  | 'unknown-filter-criterion'
  /** A `@colId` is outside its filter range, or repeats. */
  | 'bad-filter-column'
  /** A differential format id is outside `x:dxfs`. */
  | 'dxf-out-of-range';

export interface TableProblem {
  readonly code: TableProblemCode;
  readonly partName?: string;
  readonly relId?: string;
}

/** The tables and filters of one worksheet. */
export interface SheetTables {
  readonly sheetPart: string;
  readonly tables: readonly TableInfo[];
  /** `x:worksheet/x:autoFilter`. */
  readonly filter?: FilterInfo;
  readonly problems: readonly TableProblem[];
}
