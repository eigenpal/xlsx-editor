// Work counters of the table ops and of the table header guard, for the work check
// `table.filter` (change `workbook-table-editing`, tasks 2.1 and 2.3): "Count existing rows visited,
// summary builds and invalidated readers after one edit." A count is exact on every machine, a
// wall-clock limit is not. The table index counts its own builds (`workbook/table-work.ts`), and
// the checks count their own reads (`validate-work.ts`).
//
// Each call site guards its call, with the guard first in each condition, by
// `typeof __XLSX_SHIPPING__ === 'undefined'`. The package build defines the identifier as `true`,
// so the branch is dead code that the minifier removes, and with it the only reference to this
// module. No entry point exports this module. The counters hold no workbook data.

const tableEditWork = {
  /** Table ops and worksheet filter ops that the store applied, and those that it refused. */
  appliedOps: 0,
  refusedOps: 0,
  /** Table parts that an edit read from bytes into a tree. */
  tablePartParses: 0,
  /** Changed worksheet parts with tables that the header guard read. */
  guardSheets: 0,
  /** Changed worksheet parts without `x:tableParts`, which the header guard did not read. */
  guardSkips: 0,
  /** Pairs of table lists and relationship parts checked for omitted table references. */
  tableLinkChecks: 0,
  /** Changed worksheet parts with ambiguous or incomplete table lists. */
  guardWrapped: 0,
  /** Tables whose header row or merges the guard compared. */
  guardTables: 0,
  /**
   * Header cells that the guard itself compared, for a wrapped table list or ambiguous columns:
   * each column that holds a cell before or after the edit, in the header row of a table.
   */
  guardHeaderCells: 0,
  /** Records that a sort ordered, key cells that it read, and comparisons that it made. */
  sortRecords: 0,
  sortKeyCells: 0,
  sortComparisons: 0,
  /** Formula texts that a sort checked for references to the records. */
  sortReferenceTexts: 0,
  /** Rows that a sort moved to another position. */
  sortRowsMoved: 0,
  /** Data rows that a filter op evaluated, filtered cells that it read, and rows it changed. */
  filterRows: 0,
  filterKeyCells: 0,
  filterRowsChanged: 0,
  /** Cells that the distinct list read, and data rows that the visibility reader visited. */
  filterItemCells: 0,
  visibilityRows: 0,
  /** Repeated pages of one column share a summary until a workbook change. */
  filterSummaryBuilds: 0,
  filterSummaryHits: 0,
  filterOutputRows: 0,
  /** Data rows that a removal, a resize or an append checked for a filter of the session. */
  filterOwnerRows: 0,
};

/** The name of one table edit work counter. */
export type TableEditCounter = keyof typeof tableEditWork;

/** @internal Adds `units` to a counter. Call it only behind the build guard. */
export function countTableEdit(counter: TableEditCounter, units = 1): void {
  tableEditWork[counter] += Number.isInteger(units) && units >= 0 ? units : Number.NaN;
}

/** @internal The table edit work counters. Not on any entry. */
export function tableEditWorkTestRecorder(): {
  snapshot(): Readonly<Record<TableEditCounter, number>>;
  reset(): void;
} {
  return {
    snapshot: () => Object.freeze({ ...tableEditWork }),
    reset() {
      for (const k of Object.keys(tableEditWork) as TableEditCounter[]) tableEditWork[k] = 0;
    },
  };
}
