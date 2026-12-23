// The typed ops of the worksheet filter (change `workbook-table-editing`, task 2.3), and the test
// of an op name for the dispatch of `applyOp` and the sheet protection. `worksheet-filter.ts`
// applies them.
//
// ECMA-376 Part 1: a worksheet has at most one filter, its `x:autoFilter` child
// (`CT_AutoFilter`, 18.3.1.2, in `CT_Worksheet`, 18.3.1.99), so an op names the worksheet only.
// The first row of `@ref` holds the headers. `x:filterColumn/@colId` (`CT_FilterColumn`,
// 18.3.2.7) is the "zero-based" position of a column in the range, and it is the column of an op.

/** One typed op on the filter that a worksheet already has. No op adds, moves or removes it. */
export type WorksheetFilterOp =
  /**
   * Show only the records whose cell in the column `colId` holds one of `values`, as text compared
   * without regard to case, or is blank when `blank` is set. `colId` counts from 0 at the left of
   * the filter range. The criterion is saved as `x:filters` (`CT_Filters`, ECMA-376 Part 1,
   * 18.3.2.8). A row that was hidden when the workbook opened stays hidden, also when it matches.
   * An empty `values` list with no `blank` flag hides every record.
   *
   * Each cell of a filtered column holds text or is blank. A formula, a number, a date, a Boolean
   * value or an error in the column refuses the op. One op reads at most 100,000 stored rows and
   * 10,000 values, and creates at most 16,384 hidden rows for records with no stored row.
   */
  | {
      readonly op: 'setWorksheetFilter';
      readonly sheet: string;
      readonly colId: number;
      readonly values: readonly string[];
      readonly blank?: boolean;
    }
  /**
   * Remove the criterion of the column `colId`, or of every column when `colId` is absent, and
   * show the records that the filter hid in this session and that no criterion hides now. The
   * filter range stays. A criterion with content that the store does not know is refused.
   */
  | { readonly op: 'clearWorksheetFilter'; readonly sheet: string; readonly colId?: number }
  /** Evaluate the criteria again against the stored values, with the limits of a set. */
  | { readonly op: 'reapplyWorksheetFilter'; readonly sheet: string }
  /**
   * Remove every criterion and show every hidden record of the range, also the rows that were
   * hidden when the workbook opened. The file does not say why those rows are hidden
   * (`x:row/@hidden`, `CT_Row`, 18.3.1.73), so the confirmation is required. A hidden row in an
   * outline group refuses the op.
   */
  | {
      readonly op: 'showWorksheetFilterRows';
      readonly sheet: string;
      readonly confirm: 'show-hidden-rows';
    }
  /**
   * Put the records of the filter range in the order of `keys`: the first key first, and each
   * later key among the records that the earlier keys leave equal. Records that all keys leave
   * equal keep their order, and a record with only blank keys is last. A record is a whole row
   * below the first row of the range, with its cells and its row settings (`x:row`, `CT_Row`,
   * ECMA-376 Part 1, 18.3.1.73), so a hidden record moves and stays hidden. A row outside the
   * range does not move. When a record of the range is hidden, or its row has a height of 0
   * (`@ht`), an order that changes needs the confirmation, because the user does not see that record move (`worksheetRowVisibility` lists
   * these records). Every other cause of a refusal comes first. Text compares without regard to case
   * unless `caseSensitive`.
   *
   * The file does not record the order: the op writes no `x:sortState` (`CT_SortState`,
   * 18.3.1.92), and a filter that holds one is refused. A filter with criteria is refused too:
   * clear it, sort, and set it again. The limits and the other refusals are those of `sortTable`.
   */
  | {
      readonly op: 'sortWorksheetFilter';
      readonly sheet: string;
      readonly keys: readonly WorksheetSortKey[];
      readonly caseSensitive?: boolean;
      readonly confirm?: 'move-hidden-rows';
    };

/**
 * One key of `sortWorksheetFilter`: the column `colId`, which counts from 0 at the left of the
 * filter range (`x:filterColumn/@colId`, 18.3.2.7), ascending unless `descending`.
 */
export interface WorksheetSortKey {
  readonly colId: number;
  readonly descending?: boolean;
}

const WORKSHEET_FILTER_OPS: { readonly [K in WorksheetFilterOp['op']]: true } = {
  setWorksheetFilter: true,
  clearWorksheetFilter: true,
  reapplyWorksheetFilter: true,
  showWorksheetFilterRows: true,
  sortWorksheetFilter: true,
};

/** Whether an op is an op of the worksheet filter. */
export const isWorksheetFilterOp = (op: { readonly op: string }): op is WorksheetFilterOp =>
  Object.hasOwn(WORKSHEET_FILTER_OPS, op.op);
