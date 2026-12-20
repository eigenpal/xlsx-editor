// Work counters of the table edit validation (change `workbook-table-editing`, task 2.1), for
// tests. A count is exact on every machine, a wall-clock limit is not. They follow the rule of
// the store work probe (`work-probe.ts`): a shipped build removes every call.
//
// Each call site guards its call with `typeof __XLSX_SHIPPING__ === 'undefined'`. The package
// build defines `__XLSX_SHIPPING__` as `true`, so the branch is dead code that the minifier
// removes, and with it the only reference to this module. Tests run the sources, where the
// identifier is not defined, so the counters run. No entry point exports this module. The
// counters hold no workbook data, no names, and no references to tree nodes.

// No statement at the top level calls a function, so a bundler drops the module when no call
// site is left.
const work = {
  /** Table and defined names compared with a proposed table name. */
  namesCompared: 0,
  /** Tables of the sheet compared with a proposed table range. */
  rangeTablesCompared: 0,
  /** Pivot table reports of the sheet whose location was compared with a proposed range. */
  rangePivotsCompared: 0,
  /** Rows that hold cells, visited for an append. */
  appendRowsVisited: 0,
  /** Cells inside the append range that were read. */
  appendCellsRead: 0,
  /** Header cells read for the column names of a new table. */
  headerCellsRead: 0,
  /** Custom number formats (`x:numFmt`) read to find the ids that two of them share. */
  formatCodesRead: 0,
  /** Tables whose header row the header edit check compared. */
  headerTablesChecked: 0,
  /** Header cells compared between two revisions. */
  headerCellsCompared: 0,
  /** Worksheets that the reference scan skipped because they hold no formula. */
  referenceSheetsSkipped: 0,
  /** Cells that the reference scan visited. */
  referenceCellsVisited: 0,
  /** Formula texts that the reference scan read, from every source. */
  referenceFormulas: 0,
  /** Formula texts that the reference scan tokenized: the rest cannot name the table. */
  referenceTokenized: 0,
  /** Elements that the reference scan walked in extension lists and chart parts. */
  referenceElements: 0,
  /** Chart and pivot cache parts that the reference scan read. */
  referenceParts: 0,
};

/** The name of one validation work counter. */
export type TableValidationCounter = keyof typeof work;

/** @internal Adds `units` to a counter. Call it only behind the build guard. */
export function countValidationWork(counter: TableValidationCounter, units = 1): void {
  work[counter] += Number.isInteger(units) && units >= 0 ? units : Number.NaN;
}

/** @internal The validation work counters. Not on any entry. */
export function tableValidationTestRecorder(): {
  snapshot(): Readonly<Record<TableValidationCounter, number>>;
  reset(): void;
} {
  return {
    snapshot: () => Object.freeze({ ...work }),
    reset() {
      for (const k of Object.keys(work) as TableValidationCounter[]) work[k] = 0;
    },
  };
}
