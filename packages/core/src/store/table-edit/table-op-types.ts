// The typed table ops and the shared contract of their checks (change `workbook-table-editing`,
// task 2.1). The ops create, resize, extend, rename, remove and convert a table through
// `WorkbookDocumentStore.transact`; `apply.ts` writes them. The checks (`checks.ts`) are pure:
// they read a package and return a value or a refusal, and never write.
//
// ECMA-376 Part 1: a table is `x:table` (`CT_Table`, 18.5.1.2) in a table part (12.3.21); its
// columns are `x:tableColumn` (`CT_TableColumn`, 18.5.1.3) in `x:tableColumns`
// (`CT_TableColumns`, 18.5.1.4). A worksheet names its table parts in `x:tableParts`
// (`CT_TableParts`, 18.3.1.95) of `x:tablePart` (`CT_TablePart`, 18.3.1.94).

import type { XlsxPackage } from '../package/package.ts';
import type { OpRejection } from '../store/ops.ts';
import type { TableInfo, TableRange } from '../workbook/table-index.ts';

export type { FilterBaseline, OpenedFacts } from './filter-baseline.ts';

/**
 * A table of one sheet, named by its `@displayName`. Display names are unique in a workbook
 * without regard to case (18.5.1.2), so the selector matches without regard to case.
 */
export type TableSelector = string;

/** One typed table op. Each op acts on one table of one worksheet. */
export type TableOp =
  /**
   * Make a table of `ref`. Its first row is the header row: the text of each cell is the name of
   * its column. A table without a header row in its range would need a new row, a structural
   * move, so `hasHeaders` is always `true` here.
   */
  | {
      readonly op: 'createTable';
      readonly sheet: string;
      readonly ref: string;
      readonly name: string;
      readonly hasHeaders: true;
    }
  /**
   * Give the table the range `ref`, with the same header row and the same left column. The filter
   * criteria stay. A row that a filter of the session hides cannot leave the table: clear the
   * filter first. While such a row exists, the table grows to at most 100,000 records. Criteria
   * from the file alone do not limit the range. A hidden row that joins or leaves stays hidden,
   * and a clear does not show it.
   */
  | {
      readonly op: 'resizeTable';
      readonly sheet: string;
      readonly table: TableSelector;
      readonly ref: string;
    }
  /**
   * Add `count` empty records below the last record. The cells there must hold nothing. A hidden
   * row that joins stays hidden, and the filter criteria do not hide a new record until a
   * reapply. The limit of 100,000 records of `resizeTable` applies here too.
   */
  | {
      readonly op: 'appendTableRows';
      readonly sheet: string;
      readonly table: TableSelector;
      readonly count: number;
    }
  /** Set `@name` and `@displayName`. */
  | {
      readonly op: 'renameTable';
      readonly sheet: string;
      readonly table: TableSelector;
      readonly name: string;
    }
  /** Set the `@name` of the column with `@id` `column`, and the text of its header cell. */
  | {
      readonly op: 'renameTableColumn';
      readonly sheet: string;
      readonly table: TableSelector;
      readonly column: number;
      readonly name: string;
    }
  /**
   * Remove the table and keep the values and formats of its cells. A table with rows that a
   * filter of the session hides is refused: clear its filter first. A row that was hidden when
   * the workbook opened stays hidden.
   */
  | { readonly op: 'convertTableToRange'; readonly sheet: string; readonly table: TableSelector }
  /**
   * Remove the table and clear the values of its cells, hidden rows included. The confirmation is
   * required. The filter of the session refuses it as it refuses `convertTableToRange`.
   */
  | {
      readonly op: 'deleteTable';
      readonly sheet: string;
      readonly table: TableSelector;
      readonly confirm: 'delete-values';
    }
  /**
   * Put the records of the table in the order of `keys`: the first key first, and each later
   * key among the records that the earlier keys leave equal. Records that all keys leave equal
   * keep their order. A record is a whole row of the data rows, with its cells and its row
   * settings, so the header and totals rows stay in place. Text compares without case unless
   * `caseSensitive`. The sort is saved as the sort state of the table (`table-edit/sort.ts`).
   */
  | {
      readonly op: 'sortTable';
      readonly sheet: string;
      readonly table: TableSelector;
      readonly keys: readonly TableSortKey[];
      readonly caseSensitive?: boolean;
    }
  /**
   * Show only the records whose cell in the column with `@id` `column` holds one of `values`, as
   * text compared without regard to case, or is blank when `blank` is set. The criterion is saved
   * as `x:filters` (`CT_Filters`, 18.3.2.8) in the `x:filterColumn` (`CT_FilterColumn`,
   * 18.3.2.7) of the column, and each record that fails a criterion of the table gets
   * `x:row/@hidden` (18.3.1.73). A row that was hidden when the workbook opened stays hidden,
   * also when it matches.
   *
   * An empty `values` list with no `blank` flag matches no record, so it hides every record. An
   * empty text in `values` is refused: use `blank`.
   *
   * Each cell of a filtered column holds text or is blank. A formula, a number, a date, a
   * boolean or an error in the column refuses the op. One op reads at most 100,000 records and
   * 10,000 values, and creates at most 16,384 hidden rows for records with no stored row.
   */
  | {
      readonly op: 'setTableFilter';
      readonly sheet: string;
      readonly table: TableSelector;
      readonly column: number;
      readonly values: readonly string[];
      readonly blank?: boolean;
    }
  /**
   * Remove the criterion of the column with `@id` `column`, or of every column when `column` is
   * absent, and show the records that a filter of the session hid and that no criterion of the
   * table hides now. The criteria that stay evaluate again, with the limits of `setTableFilter`.
   * A criterion with content that the store does not know is refused, not dropped.
   */
  | {
      readonly op: 'clearTableFilter';
      readonly sheet: string;
      readonly table: TableSelector;
      readonly column?: number;
    }
  /**
   * Evaluate the criteria of the table again against the stored values of its records, with the
   * limits of `setTableFilter`.
   */
  | { readonly op: 'reapplyTableFilter'; readonly sheet: string; readonly table: TableSelector }
  /**
   * Remove every criterion of the table and show all its hidden data rows, also the rows that were
   * hidden when the workbook opened. The file does not say why those rows are hidden
   * (`x:row/@hidden`, 18.3.1.73), so the op never selects some of them, and the confirmation is
   * required. It is refused for rows that another filter also controls, for a hidden row in an
   * outline group, and for a criterion with content that the store does not know.
   */
  | {
      readonly op: 'showTableRows';
      readonly sheet: string;
      readonly table: TableSelector;
      readonly confirm: 'show-hidden-rows';
    };

/**
 * One key of `sortTable`: the column with `@id` `column` (`x:tableColumn`, `CT_TableColumn`,
 * 18.5.1.3), ascending unless `descending`. It is saved as one `x:sortCondition`
 * (`CT_SortCondition`, 18.3.1.91) of the sort state, whose `@caseSensitive` (`CT_SortState`,
 * 18.3.1.92) holds the one case policy of the sort.
 */
export interface TableSortKey {
  readonly column: number;
  readonly descending?: boolean;
}

/** The names of the table ops. */
export type TableOpName = TableOp['op'];

/** The refusal codes of the table ops, added to `OpRejection['code']`. */
export type TableRejectionCode =
  /** A name outside the name grammar (18.17.2.5), of the form of a cell reference
   * (18.17.5.1), or longer than 255 characters. */
  | 'table-name-invalid'
  /** A name that another table or a defined name has, without regard to case (18.5.1.2). */
  | 'table-name-taken'
  /** A header cell that is blank, repeated without regard to case, a formula, an error,
   * unreadable, or longer than 255 characters (18.5.1.3). */
  | 'table-headers-invalid'
  /** A header cell edit whose column name does not change to the same text (18.5.1.3). */
  | 'table-header'
  /** A range that meets another table, a merged range, an array or data table formula range,
   * the sheet filter, or a pivot table location. Also a worksheet filter with a table on the rows
   * of its records, or with a filtered column that a merged range or an array range meets. */
  | 'table-overlap'
  /** A range outside the grid or with fewer than 2 rows, a resize that moves the header row or
   * the left column, or an append over cells that hold a value. */
  | 'table-range-invalid'
  /** No table of that name on the sheet, no such column, or a worksheet with no filter. */
  | 'table-unknown'
  /** A table that the index cannot verify, of a type other than `worksheet`, with a totals row
   * that an append would move, or a selector that names two tables. Also a filter whose range,
   * criteria or cells the store cannot verify. */
  | 'table-unverified'
  /** A reference that names what the op changes, which this version cannot rewrite. */
  | 'table-reference'
  /** `deleteTable`, `showTableRows` or `showWorksheetFilterRows` without the confirmation. */
  | 'table-destructive'
  /** An op name that is not a typed op. Such an op never reaches a cell write. */
  | 'unsupported-op';

/** A table that `resolveTable` found, with its index entry. */
export interface ResolvedTable {
  readonly info: TableInfo;
  readonly sheetName: string;
  readonly sheetPart: string;
}

/**
 * The table that the reference check reads: an existing table (`ResolvedTable`), or a table that
 * `createTable` would make, which has no part yet. Only these fields are read.
 */
export interface ReferenceSubject {
  readonly info: Pick<TableInfo, 'displayName' | 'name' | 'range' | 'partName'> & {
    readonly columns: readonly { readonly name: string; readonly id?: number }[];
  };
  readonly sheetPart: string;
}

/**
 * What a filter edit reads of the owner of the filter: a table (`ResolvedTable`), or the
 * worksheet (`worksheet-filter.ts`). `partName` is the part that holds the `x:autoFilter`, and
 * the session marks of the hidden rows name it. `columns` gives a column by its offset in the
 * filter range (`x:filterColumn/@colId`, 18.3.2.7).
 */
export interface FilterSubject {
  readonly sheetName: string;
  readonly sheetPart: string;
  readonly info: Pick<TableInfo, 'displayName' | 'partName'> & {
    readonly columns: {
      readonly [colId: number]: { readonly name: string; readonly id?: number } | undefined;
    };
  };
}

/**
 * What a sort reads of the owner of the records: a table (`ResolvedTable`), or the filter of the
 * worksheet, whose `partName` is the worksheet part and whose `columns` list is empty
 * (`sort.ts`). `dataRows` gives the first and the last record.
 */
export interface SortSubject {
  readonly sheetName: string;
  readonly sheetPart: string;
  readonly info: Pick<TableInfo, 'displayName' | 'partName' | 'range' | 'dataRows' | 'filter'> & {
    readonly columns: readonly {
      readonly id: number | undefined;
      readonly name: string;
      readonly col: number;
    }[];
  };
}

/** What an op changes, for the reference check. */
export type TableChange =
  | { readonly kind: 'rename'; readonly to: string }
  /** `convertTableToRange` and `deleteTable`. */
  | { readonly kind: 'remove' }
  /**
   * `resizeTable`: the `@id` of each column that the new range leaves out, and the new range,
   * which decides the formula cells that the resize moves into or out of the table.
   */
  | {
      readonly kind: 'columns';
      readonly removed: readonly number[];
      readonly range?: TableRange;
      /** The names of the columns that a wider range adds. */
      readonly added?: readonly string[];
    }
  | { readonly kind: 'column-name'; readonly column: number; readonly to: string }
  /** `createTable`: a new name, and new column names, that a formula can already name. */
  | { readonly kind: 'create' };

/**
 * The checks that the table ops call. Each returns a refusal whose `subject` names the first
 * item that refuses in words a user reads, or `undefined` (or a value) when the op may go on.
 * No check throws on file input, and each reads only existing cells and elements.
 */
export interface TableChecks {
  /** The table that `selector` names on `sheet`. */
  resolveTable(
    pkg: XlsxPackage,
    sheet: string,
    selector: TableSelector
  ): ResolvedTable | OpRejection;
  /** Why `name` cannot name a table; `except` is the table that a rename renames. */
  tableNameRejection(
    pkg: XlsxPackage,
    name: string,
    except?: ResolvedTable
  ): OpRejection | undefined;
  /** Why `range` of the sheet cannot be a table; `except` is the table that a resize resizes. */
  tableRangeRejection(
    pkg: XlsxPackage,
    sheetPart: string,
    range: TableRange,
    except?: ResolvedTable
  ): OpRejection | undefined;
  /** Why the existing cells of `range` are not empty, for an append. */
  emptyRowsRejection(
    pkg: XlsxPackage,
    sheetPart: string,
    range: TableRange
  ): OpRejection | undefined;
  /** The text of each header cell of the first row of `range`, or why one cannot name a column. */
  headerNames(
    pkg: XlsxPackage,
    sheetPart: string,
    range: TableRange
  ): readonly string[] | OpRejection;
  /**
   * Why a transaction from `before` to `after` changed a header cell of a table of one of
   * `sheetParts` to text other than the name of its column in `after`. It reads only the header
   * cells of the tables of those sheets.
   */
  headerEditRejection(
    before: XlsxPackage,
    after: XlsxPackage,
    sheetParts: readonly string[]
  ): OpRejection | undefined;
  /** Why a reference that names what `change` changes stops the op. */
  tableReferenceRejection(
    pkg: XlsxPackage,
    table: ReferenceSubject,
    change: TableChange
  ): OpRejection | undefined;
}
