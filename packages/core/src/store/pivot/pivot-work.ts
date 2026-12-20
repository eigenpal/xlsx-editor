// The work counters of the report preview: work check `report.preview` of the change
// `workbook-pro-modules` (`work-checks.md`, step `report-read`). A count is exact on every
// machine, a wall-clock limit is not. Same rule as the work probe of the change
// `workbook-action-performance` (`store/work-probe.ts`): a shipped build removes every call.
//
// Each call site guards its call with `typeof __XLSX_SHIPPING__ === 'undefined'`. The package
// build and the demo builds define `__XLSX_SHIPPING__` as `true`, so the branch is dead code
// that the minifier removes, and with it the only reference to this module. Tests run the
// sources, where the identifier is not defined, so the counters run. No entry point exports
// this module. The counters hold no workbook data, no names, and no references to tree nodes.
//
// The preview must read only the report and cache definitions and the stored output cells. A
// preview that reads a records part, or that changes the package, has started a refresh. A
// test reads these counters, with the package identity, to show that it does not.

// No statement at the top level calls a function, so a bundler drops the module when no call
// site is left.
const work = {
  /** Calls of `pivotTablePreview` that missed its cache. */
  previews: 0,
  /** Report parts (`x:pivotTableDefinition`) read with the XML reader. */
  tablePartsRead: 0,
  /** Cache definition parts (`x:pivotCacheDefinition`) read with the XML reader. */
  cachePartsRead: 0,
  /** Indexed cells visited in the rows of report locations. */
  outputCellsRead: 0,
  /**
   * Cells compared with the opened workbook, or checked for a formula, for the stale state of a
   * report. Both share the cell budget of the preview.
   */
  comparedCells: 0,
  /**
   * Cells of the sheet indexes that a preview built cold (`sheetIndex`). The grid builds the
   * same shared index when it shows the sheet, so this is counted apart from the visits.
   */
  coldIndexCells: 0,
  /**
   * Workbook relationships visited to list the caches: each relationship once, to build one map,
   * and one lookup for each `x:pivotCache` entry. A scan of the relationships for each entry
   * would grow with their product.
   */
  relationshipVisits: 0,
  /**
   * Sheets visited for the facts that every cache of one preview shares: whether a session edit
   * changed a sheet, whether a sheet asks for a full calculation, and whether a sheet can hold a
   * formula. Each fact visits each sheet at most once for each preview.
   */
  sheetPartsChecked: 0,
  /**
   * Listed cache parts read to summarize the candidates of a `@cacheId`: once for each id of one
   * preview, however many reports name it.
   */
  candidateEntries: 0,
  /** Formula ranges of a source sheet compared with a source box, charged to the cell budget. */
  rangeComparisons: 0,
  /** Workbook sheet names decoded (`ST_Xstring`) to resolve source names: once for each index. */
  sheetNamesDecoded: 0,
  /** Worksheet parts whose relationships the preview read to find reports: once for each part. */
  ownerPartsRead: 0,
  /** Pairs of locations compared for overlap. */
  overlapPairs: 0,
  /** Entries that a bounded cache of the preview evicted, to be read again when needed. */
  cacheEvictions: 0,
  /** Records parts (`x:pivotCacheRecords`) read. The preview never reads one. */
  recordsPartsRead: 0,
  /** Records checked by `readPivotCacheRecords`. */
  recordsRead: 0,
};

/** The name of one report preview counter. */
export type PivotWorkCounter = keyof typeof work;

/** @internal Adds `units` to a counter. */
export function countPivotWork(counter: PivotWorkCounter, units = 1): void {
  work[counter] += Number.isInteger(units) && units >= 0 ? units : Number.NaN;
}

/** @internal The report preview counters, for tests. Not on any entry. */
export function pivotWorkTestRecorder(): {
  snapshot(): Readonly<Record<PivotWorkCounter, number>>;
  reset(): void;
} {
  return {
    snapshot: () => Object.freeze({ ...work }),
    reset() {
      for (const k of Object.keys(work) as PivotWorkCounter[]) work[k] = 0;
    },
  };
}
