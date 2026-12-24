// Work counters for tests that the edit and action checks read (change
// `workbook-action-performance`, task 1.2, and the counter list of its design, "Initial
// measurements and missing counters"). A count is exact on every machine, a wall-clock limit is
// not. Same rule as `sheetIndexTestRecorder` (`workbook/sheet-index.ts`) and
// `layoutWorkTestRecorder` (`layout/sheet-layout.ts`), with one difference: a shipped build
// removes every call.
//
// Each call site guards its call with `typeof __XLSX_SHIPPING__ === 'undefined'`. The package
// build defines `__XLSX_SHIPPING__` as `true`, so the branch is dead code that the minifier
// removes, and with it the only reference to this module. Tests and the bench scripts run the
// sources, where the identifier is not defined, so the counters run. No entry point exports
// this module.
//
// A build counts one rebuild of a cache that its owner keeps for each part or sheet index
// revision (a miss of its `WeakMap`), and its units are the entries that the build reads. A
// visit counts entries that a call reads without a cache. A copy counts the entries that a new
// array holds. Every counter is a finite nonnegative integer. The counters hold no workbook
// data, no names, and no references to tree nodes.

// No statement at the top level calls a function, so a bundler drops the module when no call
// site is left.
const work = {
  /**
   * `blockedCells` (`store/clear-range.ts`): the builds from the whole index, the derivations
   * from a row delta (`store/row-facts.ts`), and the cells that both read.
   */
  blockedCellsBuilds: 0,
  blockedCellsDeltas: 0,
  blockedCellsVisits: 0,
  /** `masterCells` (`store/clear-range.ts`): builds, derivations and cells, as `blockedCells`. */
  masterCellsBuilds: 0,
  masterCellsDeltas: 0,
  masterCellsVisits: 0,
  /** `arrayRangesOf` (`store/cells.ts`): builds, derivations and cells, as `blockedCells`. */
  arrayRangesBuilds: 0,
  arrayRangesDeltas: 0,
  arrayRangesVisits: 0,
  /** `workbookHasFormula` (`store/calc.ts`): the calls, each over every sheet of `x:sheets`. */
  workbookFormulaChecks: 0,
  /**
   * `partHasFormula` (`store/calc.ts`): the scans of a whole part, the derivations from a row
   * delta (`store/row-facts.ts`), and the elements that both read.
   */
  formulaScans: 0,
  formulaFactDeltas: 0,
  formulaScanElements: 0,
  /**
   * `sheetFacts` (`editor/sheet-facts.ts`): the cache builds, and the indexed cells read. A
   * build over an index that `sheetIndex` made reads the column sets and no cell.
   */
  sheetFactsBuilds: 0,
  sheetFactsVisits: 0,
  /**
   * `readSelectionTotals` (`editor/selection-totals.ts`): the rows, the columns and the cells with
   * content that the walk of a selection reads.
   */
  selectionTotalSteps: 0,
  /**
   * `hiddenLines` (`editor/sheet-facts.ts`): the cache builds for the keys, which read the frozen
   * band (an edit reads the lines' own records and builds none), the rows of the index that they
   * read, and the `x:col` elements that they read. A build over an index that `sheetIndex` made
   * reads no row: a lookup reads the row record.
   */
  hiddenLinesBuilds: 0,
  hiddenLinesRows: 0,
  hiddenLinesCols: 0,
  /**
   * `sortedKeys` (`layout/row-keys.ts`): the cache builds, and the keys that they sort. Only
   * an index that `sheetIndex` did not make needs a build: the row records keep their columns
   * in order.
   */
  sortedKeysBuilds: 0,
  sortedKeysEntries: 0,
  /** `recordRowDelta` (`workbook/row-delta.ts`): the records, and the changed rows they list. */
  rowDeltaRecords: 0,
  rowDeltaChanges: 0,
  /**
   * `sheetIndex` (`workbook/sheet-index.ts`), beside its own recorder: the indexes derived from
   * a row delta and the rows that they index again, the tree nodes copied and the slots that
   * the copies hold, the indexes that reuse the index of the same `x:sheetData`, the full builds
   * after a refused derivation, and the copies of `order` and the keys that they hold.
   */
  sheetIndexDeltas: 0,
  sheetIndexRowsReindexed: 0,
  sheetIndexNodesCopied: 0,
  sheetIndexSlotsCopied: 0,
  sheetIndexReuses: 0,
  sheetIndexFallbacks: 0,
  sheetIndexOrderCopies: 0,
  sheetIndexOrderEntries: 0,
  /**
   * The block lists of the derived masters and clear cells (`store/row-item-list.ts`): the new
   * lists of block references, the references that they hold, and the items of the blocks that
   * a patch rebuilt. Every other block is shared with the previous revision.
   */
  rowItemListCopies: 0,
  rowItemReferencesCopied: 0,
  rowItemsCopied: 0,
  /**
   * The column sets of the valued cells (`workbook/column-sets.ts`): the full builds, the cells
   * that the builds and the updates read, and the column sets that a derived index updates.
   */
  columnSetBuilds: 0,
  columnSetCells: 0,
  columnSetUpdates: 0,
  /**
   * `touchedPartViolation` (`store/part-checks.ts`): the calls, the worksheet parts that it
   * checks, the `x:sheetData` children that it reads for the row order, and the changed rows.
   */
  touchedPartChecks: 0,
  touchedSheetParts: 0,
  touchedRowVisits: 0,
  touchedChangedRows: 0,
  /**
   * The worksheet parts with no row walk: the transaction kept `x:sheetData`, or the changed rows
   * came from a proven row delta. Then the fallbacks to the walk: no delta from the
   * `x:sheetData` before the transaction, or a delta that the sheet indexes do not prove
   * (`deltaRows`).
   */
  touchedSameRows: 0,
  touchedDeltaParts: 0,
  touchedDeltaMisses: 0,
  touchedDeltaUnproven: 0,
  /** The text index of the shared string table (`store/shared-strings.ts`): builds and items. */
  sharedStringIndexBuilds: 0,
  sharedStringIndexItems: 0,
  /** The copies of the item list of the shared string table, and the children that they hold. */
  sharedStringCopies: 0,
  sharedStringItemsCopied: 0,
  /** `structureBlocker` (`store/structure/structure.ts`): the calls and the sheets it checks. */
  structureChecks: 0,
  structureSheetVisits: 0,
  /** The sheets whose verdict a structure check reused, with every input that it read unchanged. */
  structureSheetReuses: 0,
  /** `withChild` (`store/store/tree-edit.ts`): the child lists copied and the nodes they hold. */
  childListCopies: 0,
  childNodesCopied: 0,
  /**
   * The row axis of the layout geometry (`layout/sheet-layout.ts`): the full builds, which read
   * every row of the sheet, the derivations from a row delta, which read only the changed rows,
   * and the full builds that had a delta but could not prove a derivation (`rowAxisFallbacks`).
   */
  rowAxisBuilds: 0,
  rowAxisDeltas: 0,
  rowAxisFallbacks: 0,
  /**
   * `axisWithSizes` (`layout/axis.ts`): the blocks that a derivation rebuilt, the segments that
   * they hold, and the block references of the new axis. Every other block is shared.
   */
  rowAxisBlocksCopied: 0,
  rowAxisSegmentsCopied: 0,
  rowAxisReferencesCopied: 0,
  /**
   * The history of the store (`store/store/history-charge.ts`, task 4.3): the nodes and the list
   * slots that the charge of each new or moved entry reads, in both directions, the moved entries
   * that reused a charge and read none, and the entries that the history limits dropped.
   */
  historyChargeNodes: 0,
  historyChargeSlots: 0,
  historyChargeReuses: 0,
  historyEvictions: 0,
};

/** The name of one work counter. */
export type WorkCounter = keyof typeof work;

/** The value of every work counter. */
export type WorkCounts = Readonly<Record<WorkCounter, number>>;

/** The counter names, in a fixed order. */
export function workCounterNames(): readonly WorkCounter[] {
  return Object.keys(work) as WorkCounter[];
}

/**
 * @internal Adds `units` to a counter. Call it only behind the build guard, as the header of
 * this file shows. A unit count that is not a finite nonnegative integer is a bug in the probe:
 * the counter becomes `NaN`, and a test that reads it fails.
 */
export function countWork(counter: WorkCounter, units = 1): void {
  work[counter] += Number.isInteger(units) && units >= 0 ? units : Number.NaN;
}

/** @internal The work counters of the store, layout and editor. Not on any entry. */
export function workProbeTestRecorder(): {
  /** A copy of every counter. */
  snapshot(): WorkCounts;
  /** Sets every counter to 0. */
  reset(): void;
} {
  return {
    snapshot: () => Object.freeze({ ...work }),
    reset() {
      for (const k of workCounterNames()) work[k] = 0;
    },
  };
}
