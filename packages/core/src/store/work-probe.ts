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
  /** `blockedCells` (`store/clear-range.ts`): the cache builds, and the indexed cells read. */
  blockedCellsBuilds: 0,
  blockedCellsVisits: 0,
  /** `masterCells` (`store/clear-range.ts`): the cache builds, and the indexed cells read. */
  masterCellsBuilds: 0,
  masterCellsVisits: 0,
  /** `arrayRangesOf` (`store/cells.ts`): the cache builds, and the indexed cells read. */
  arrayRangesBuilds: 0,
  arrayRangesVisits: 0,
  /** `workbookHasFormula` (`store/calc.ts`): the calls, each over every sheet of `x:sheets`. */
  workbookFormulaChecks: 0,
  /** `partHasFormula` (`store/calc.ts`): the scans of a part, and the elements that they read. */
  formulaScans: 0,
  formulaScanElements: 0,
  /** `sheetFacts` (`editor/sheet-facts.ts`): the cache builds, and the indexed cells read. */
  sheetFactsBuilds: 0,
  sheetFactsVisits: 0,
  /** `hiddenLines` (`editor/sheet-facts.ts`): the cache builds, and the rows of the index. */
  hiddenLinesBuilds: 0,
  hiddenLinesRows: 0,
  /** `sortedKeys` (`layout/sheet-layout.ts`): the cache builds, and the keys that they sort. */
  sortedKeysBuilds: 0,
  sortedKeysEntries: 0,
  /**
   * `touchedPartViolation` (`store/part-checks.ts`): the calls, the worksheet parts that it
   * checks, the `x:sheetData` children that it reads for the row order, and the changed rows.
   */
  touchedPartChecks: 0,
  touchedSheetParts: 0,
  touchedRowVisits: 0,
  touchedChangedRows: 0,
  /** The text index of the shared string table (`store/shared-strings.ts`): builds and items. */
  sharedStringIndexBuilds: 0,
  sharedStringIndexItems: 0,
  /** The copies of the item list of the shared string table, and the children that they hold. */
  sharedStringCopies: 0,
  sharedStringItemsCopied: 0,
  /** `structureBlocker` (`store/structure/structure.ts`): the calls and the sheets they read. */
  structureChecks: 0,
  structureSheetVisits: 0,
  /** `withChild` (`store/store/tree-edit.ts`): the child lists copied and the nodes they hold. */
  childListCopies: 0,
  childNodesCopied: 0,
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
