// Work counters of the table index and the table preview, for tests (change
// `workbook-table-editing`, work check `table.preview`). A count is exact on every machine, a
// wall-clock limit is not. They follow the rule of the store work probe: a shipped build removes
// every call.
//
// Each call site guards its call with `typeof __XLSX_SHIPPING__ === 'undefined'`. The package
// build defines `__XLSX_SHIPPING__` as `true`, so the branch is dead code that the minifier
// removes, and with it the only reference to this module. Tests run the sources, where the
// identifier is not defined, so the counters run. No entry point exports this module. The
// counters hold no workbook data, no names, and no references to tree nodes.

// No statement at the top level calls a function, so a bundler drops the module when no call
// site is left.
const work = {
  /** Table parts decoded and parsed: one for each part object that is not in the cache. */
  definitionParses: 0,
  /** Definitions that the bounded cache dropped to stay inside its limits. */
  definitionEvictions: 0,
  /** Definitions that were too large to keep in the cache. */
  definitionsNotKept: 0,
  /** Sheet indexes and style facts that the bounded caches dropped or did not keep. */
  cacheEvictions: 0,
  cacheNotKept: 0,
  /** Table definitions read into a sheet index. */
  definitionReads: 0,
  /**
   * Style facts of a Styles part read for the sheet index: the table style bands, the cell style
   * names and the differential format count. One for each Styles part object that is not in the
   * bounded cache. A Styles part with a foreign root, or no Styles part, counts neither.
   */
  styleFactsBuilds: 0,
  /** Style facts that a sheet index build found in the bounded cache. */
  styleFactsHits: 0,
  /** Builds of the sheet index of tables. */
  sheetBuilds: 0,
  /** Relationships of a sheet read to resolve its table parts, on a build only. */
  relationshipReads: 0,
  /** Table parts compared by identity to reuse a sheet index. */
  partChecks: 0,
  /** Content types read for table parts, on a build only. */
  contentTypeReads: 0,
  /**
   * Content type texts compared with the table content type (`isTableContentType`). A build or a
   * formula scope compares each distinct text once.
   */
  contentTypeChecks: 0,
  /** Pairs of tables compared for an overlap. */
  overlapChecks: 0,
  /** Tables that a preview compares with its viewport. */
  tableVisits: 0,
  /** Steps of the binary search for the filter column of a header cell. */
  filterSearchSteps: 0,
  /** `x:filterColumn` elements read. */
  filterColumns: 0,
  /** Header cells looked up by their cell key. */
  headerReads: 0,
  /** Row lookups by row number. */
  rowLookups: 0,
  /** Cells looked up by their cell key, the header cells included. */
  cellLookups: 0,
};

/** The name of one table work counter. */
export type TableWorkCounter = keyof typeof work;

/** @internal Adds `units` to a counter. Call it only behind the build guard. */
export function countTableWork(counter: TableWorkCounter, units = 1): void {
  work[counter] += Number.isInteger(units) && units >= 0 ? units : Number.NaN;
}

/** @internal The table work counters. Not on any entry. */
export function tableWorkTestRecorder(): {
  snapshot(): Readonly<Record<TableWorkCounter, number>>;
  reset(): void;
} {
  return {
    snapshot: () => Object.freeze({ ...work }),
    reset() {
      for (const k of Object.keys(work) as TableWorkCounter[]) work[k] = 0;
    },
  };
}
