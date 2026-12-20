// The report preview sites that the checks of this folder cover, as a fixed list. Each entry
// names one subject of the action inventory: a consumer site with the path from the site to its
// reader, or a route. It also names the adapters and states that the inventory requires, and the
// calls or counters that every record of the site must show as nonzero. `runChecks` compares the
// list with the inventory, so a renamed, moved, added, or removed site fails before any record
// is given (`index.ts`).
//
// The sites are those of the pivot table sources (`packages/core/src/store/pivot/`), and the
// callers outside them whose body the pivot table work changed: the save copy of the store in
// the save of the automation host and the editor, the pivot table notice of the sheet state, and
// the opened facts of the editor load. Every one is in core.

import type { Adapter, Resolution, SubjectState } from '../../action-inventory/index.ts';

/** The owner name: every check ID and every site label starts with it. */
export const OWNER = 'reports';

/** The folder of the report preview sources. */
export const PIVOT_DIR = 'packages/core/src/store/pivot';

const CELLS = 'pivot-cells.ts';
const PREVIEW = 'pivot-preview.ts';
const RECORDS = 'pivot-records.ts';

const symbol = (file: string, name: string) => `${PIVOT_DIR}/${file}#${name}`;
const consumer = (file: string, name: string, reader: string, n: number) =>
  `consumer:${symbol(file, name)}:store.${reader}:${n}`;

/** One site, as the inventory must list it. */
export interface Site {
  /** A constant label for errors. It names no path. */
  readonly label: string;
  readonly kind: 'consumer' | 'route';
  /** For a consumer: how it reaches its reader. */
  readonly resolution?: Resolution;
  /** For a consumer: the helpers between the site and its reader, nearest first. */
  readonly via?: readonly string[];
  readonly adapters: readonly Adapter[];
  /** The states that need records. */
  readonly states: readonly SubjectState[];
  /** The calls or counters that every record of the site must show as nonzero. */
  readonly calls: readonly string[];
}

const CORE: readonly Adapter[] = ['core'];
const ACTIVE: readonly SubjectState[] = ['active'];
/** The lifecycle states of a subscription (`link.ts`). */
const LIFECYCLE: readonly SubjectState[] = ['active', 'inactive', 'reopened', 'disposed'];

// `pivot-cells.ts`: the stored cells of a report location or a source range.
/** `indexOf`, the counted branch: the sources and the tests. */
export const INDEX_COUNTED = consumer(CELLS, 'indexOf', 'sheetIndex', 1);
/** `indexOf`, the shipped branch: only a build with `__XLSX_SHIPPING__` runs it. */
export const INDEX_SHIPPED = consumer(CELLS, 'indexOf', 'sheetIndex', 2);
export const INDEX_PROBLEMS = consumer(CELLS, 'sheetIndexProblems', 'sheetIndex', 1);
export const STORED_CELLS = consumer(CELLS, 'storedCellsIn', 'sheetIndex', 1);
export const FORMULA_RANGES = consumer(CELLS, 'rangesOf', 'sheetIndex', 1);
/** `formulaIn` through `rangesOf`: the `@ref` ranges of the formulas of the sheet. */
export const FORMULA_BY_RANGE = consumer(CELLS, 'formulaIn', 'sheetIndex', 1);
/** `formulaIn` through its own walk of the cells inside the box. */
export const FORMULA_BY_CELL = consumer(CELLS, 'formulaIn', 'sheetIndex', 2);
/** `rangeChanged`, the index of the old revision. */
export const RANGE_BEFORE = consumer(CELLS, 'rangeChanged', 'sheetIndex', 1);
/** `rangeChanged`, the index of the new revision. */
export const RANGE_AFTER = consumer(CELLS, 'rangeChanged', 'sheetIndex', 2);

// `pivot-preview.ts`: the preview of every report of a workbook.
/** `previewWithBudget`, the index of the package that the preview reads. */
export const PREVIEW_BOOK = consumer(PREVIEW, 'previewWithBudget', 'workbookIndex', 1);
/** `previewWithBudget`, the index of the opened package, through `buildPreview`. */
export const PREVIEW_OPENED = consumer(PREVIEW, 'previewWithBudget', 'workbookIndex', 2);
export const PREVIEW_STRINGS = consumer(PREVIEW, 'previewWithBudget', 'sharedStringItems', 1);
export const BUILD_OPENED = consumer(PREVIEW, 'buildPreview', 'workbookIndex', 1);
export const BUILD_STRINGS = consumer(PREVIEW, 'buildPreview', 'sharedStringItems', 1);
export const FACTS_OPENED = consumer(PREVIEW, 'workbookFacts', 'workbookIndex', 1);
/** `workbookFacts`, the shared string items of the opened package. */
export const FACTS_STRINGS_OPENED = consumer(PREVIEW, 'workbookFacts', 'sharedStringItems', 1);
/** `workbookFacts`, the shared string items of the package that the preview reads. */
export const FACTS_STRINGS_CURRENT = consumer(PREVIEW, 'workbookFacts', 'sharedStringItems', 2);

// `pivot-records.ts`: the checked read of the records of one cache.
export const CACHE_RECORDS = consumer(RECORDS, 'readPivotCacheRecords', 'workbookIndex', 1);

// `pivot-invalidation.ts`: the save copy ops after a session edit.
const INVALIDATION = 'pivot-invalidation.ts';
const INVALIDATIONS = 'pivotCacheInvalidations';
/** The index of the package that a save writes. */
export const INVALID_BOOK = consumer(INVALIDATION, INVALIDATIONS, 'workbookIndex', 1);
/** The index of the opened package. */
export const INVALID_OPENED = consumer(INVALIDATION, INVALIDATIONS, 'workbookIndex', 2);
export const INVALID_STRINGS_OPENED = consumer(INVALIDATION, INVALIDATIONS, 'sharedStringItems', 1);
export const INVALID_STRINGS_CURRENT = consumer(
  INVALIDATION,
  INVALIDATIONS,
  'sharedStringItems',
  2
);

// The callers outside the pivot table sources.
const CORE_SRC = 'packages/core/src';
const at = (path: string, name: string) => `${path}#${name}`;
const MODEL = `${CORE_SRC}/editor/editor-model.ts`;
const PROTECTION = `${CORE_SRC}/store/store/sheet-protection.ts`;
const HOST = `${CORE_SRC}/automation/host.ts`;
const SERVER = 'packages/editor-api/src/runtime/server.ts';
/** `sheetState`, the sheet index for the stale state of formula results. */
export const STATE_INDEX = `consumer:${at(MODEL, 'sheetState')}:store.sheetIndex:1`;
/** `sheetState`, the sheet index of the locked cell check of a protected sheet. */
export const STATE_LOCK_INDEX = `consumer:${at(MODEL, 'sheetState')}:store.sheetIndex:2`;
export const STATE_LOCK_STYLES = `consumer:${at(MODEL, 'sheetState')}:store.styleLists:1`;
export const LOAD_BOOK = `consumer:${at(`${CORE_SRC}/editor/load-steps.ts`, 'readWorkbookForLoad')}:store.workbookIndex:1`;
export const LOAD_SUBSCRIBE = `consumer:${at(`${CORE_SRC}/editor/xlsx-editor.ts`, 'Editor.loadBytes')}:editor.subscribe:1`;
export const HOST_INDEX = `consumer:${at(HOST, 'createStoreAutomationHost')}:store.sheetIndex:1`;
export const HOST_STYLES = `consumer:${at(HOST, 'createStoreAutomationHost')}:store.styleLists:1`;
export const HOST_BOOK = `consumer:${at(HOST, 'createStoreAutomationHost')}:store.workbookIndex:1`;
export const SERVER_INDEX = `consumer:${at(SERVER, 'createServer')}:store.sheetIndex:1`;
export const SERVER_STYLES = `consumer:${at(SERVER, 'createServer')}:store.styleLists:1`;
export const SERVER_BOOK = `consumer:${at(SERVER, 'createServer')}:store.workbookIndex:1`;
/** The save route of the editor instance. */
export const SAVE_ROUTE = 'editor-api:XlsxEditorInstance#save';
const SESSION = at(`${CORE_SRC}/editor/file-session.ts`, 'createWorkbookFileSession');
const NEW_BOOK = `${CORE_SRC}/store/file/new-workbook.ts`;
/**
 * `store.subscribe` of the save source of a file session binding. The source captures the save
 * copy of the bound store for a manual save, an autosave and a recovery copy. The `files` owner
 * checks the other subjects of the session; this site is listed here for its pivot cache flags.
 */
export const SESSION_SOURCE = `consumer:${SESSION}:editor.subscribe:1`;
/** `workbookFromTemplate`, which writes the save copy of the new workbook after the resets. */
export const TEMPLATE_BOOK = `consumer:${at(NEW_BOOK, 'workbookFromTemplate')}:store.workbookIndex:1`;
/** The workbook index of the reset check of `workbookFromTemplate` (`formulaInResets`). */
export const TEMPLATE_RESETS_BOOK = `consumer:${at(NEW_BOOK, 'workbookFromTemplate')}:store.workbookIndex:2`;
/** The sheet index of the reset check of `workbookFromTemplate` (`formulaInResets`). */
export const TEMPLATE_SHEET = `consumer:${at(NEW_BOOK, 'workbookFromTemplate')}:store.sheetIndex:1`;
const formulaInResets = at(NEW_BOOK, 'formulaInResets');

/**
 * The subject ID prefixes of the callers outside the pivot table sources: a subject with one of
 * them that the list does not hold is a new site with no check.
 */
export const OWNED_PREFIXES: readonly string[] = [
  `consumer:${at(MODEL, 'sheetState')}:`,
  `consumer:${at(`${CORE_SRC}/editor/load-steps.ts`, 'readWorkbookForLoad')}:`,
  `consumer:${at(`${CORE_SRC}/editor/xlsx-editor.ts`, 'Editor.loadBytes')}:`,
  `consumer:${at(HOST, 'createStoreAutomationHost')}:`,
  `consumer:${at(SERVER, 'createServer')}:`,
];

const indexOf = symbol(CELLS, 'indexOf');
const rangesOf = symbol(CELLS, 'rangesOf');
const buildPreview = symbol(PREVIEW, 'buildPreview');
const workbookFacts = symbol(PREVIEW, 'workbookFacts');

const site = (
  label: string,
  resolution: Resolution,
  via: readonly string[],
  calls: readonly string[],
  states: readonly SubjectState[] = ACTIVE
): Site => ({
  label: `${OWNER}.site.${label}`,
  kind: 'consumer',
  resolution,
  via,
  adapters: CORE,
  states,
  calls,
});

const lockedCellIn = at(PROTECTION, 'lockedCellIn');
const lockReader = at(PROTECTION, 'lockReader');
const hostPlan = at(HOST, 'plan');
/** The host's path to the sheet index: a range read. */
const HOST_READ = [hostPlan, at(HOST, 'readRange'), at(HOST, 'worksheetPart')];
/** The host's path to the lock reader: the locked cell check of a write. */
const HOST_LOCK = [hostPlan, at(HOST, 'writeOps'), at(HOST, 'cellLocked'), lockReader];
const OPEN = [at(HOST, 'openAutomationHost'), at(HOST, 'createStoreAutomationHost')];

const PREVIEW_CALLS = ['previewWithBudget', 'previews'];
/** A preview with an opened package compares cells, so it visits the cells of both revisions. */
const OPENED_CALLS = [...PREVIEW_CALLS, 'opened', 'comparedCells'];

/** The fixed sites. */
export const SITES: Readonly<Record<string, Site>> = {
  [INDEX_COUNTED]: site('index-counted', 'direct', [], ['coldIndexCells', 'sheetIndexBuilds']),
  [INDEX_SHIPPED]: site('index-shipped', 'direct', [], ['shipped', 'shippedIndexCalls']),
  [INDEX_PROBLEMS]: site('index-problems', 'helper', [indexOf], ['sheetIndexProblems']),
  [STORED_CELLS]: site('stored-cells', 'helper', [indexOf], ['storedCellsIn', 'outputCellsRead']),
  [FORMULA_RANGES]: site('formula-ranges', 'helper', [indexOf], ['formulaIn', 'comparedCells']),
  [FORMULA_BY_RANGE]: site(
    'formula-by-range',
    'helper',
    [rangesOf, indexOf],
    ['formulaIn', 'comparedCells']
  ),
  [FORMULA_BY_CELL]: site('formula-by-cell', 'helper', [indexOf], ['formulaIn', 'comparedCells']),
  [RANGE_BEFORE]: site('range-before', 'helper', [indexOf], ['rangeChanged', 'comparedCells']),
  [RANGE_AFTER]: site('range-after', 'helper', [indexOf], ['rangeChanged', 'comparedCells']),
  [PREVIEW_BOOK]: site('preview-book', 'direct', [], ['previewWithBudget']),
  [PREVIEW_OPENED]: site('preview-opened', 'helper', [buildPreview, workbookFacts], OPENED_CALLS),
  [PREVIEW_STRINGS]: site('preview-strings', 'helper', [buildPreview, workbookFacts], OPENED_CALLS),
  [BUILD_OPENED]: site('build-opened', 'helper', [workbookFacts], OPENED_CALLS),
  [BUILD_STRINGS]: site('build-strings', 'helper', [workbookFacts], OPENED_CALLS),
  [FACTS_OPENED]: site('facts-opened', 'direct', [], OPENED_CALLS),
  [FACTS_STRINGS_OPENED]: site('facts-strings-opened', 'direct', [], OPENED_CALLS),
  [FACTS_STRINGS_CURRENT]: site('facts-strings-current', 'direct', [], OPENED_CALLS),
  [CACHE_RECORDS]: site('cache-records', 'direct', [], ['readPivotCacheRecords']),
  [INVALID_BOOK]: site('invalid-book', 'direct', [], ['pivotCacheInvalidations']),
  [INVALID_OPENED]: site('invalid-opened', 'direct', [], ['pivotCacheInvalidations']),
  [INVALID_STRINGS_OPENED]: site(
    'invalid-strings-opened',
    'direct',
    [],
    ['pivotCacheInvalidations', 'comparedCells']
  ),
  [INVALID_STRINGS_CURRENT]: site(
    'invalid-strings-current',
    'direct',
    [],
    ['pivotCacheInvalidations', 'comparedCells']
  ),
  [STATE_INDEX]: site('state-index', 're-export', [], ['sheetState']),
  [STATE_LOCK_INDEX]: site('state-lock-index', 'helper', [lockedCellIn], ['sheetState']),
  [STATE_LOCK_STYLES]: site(
    'state-lock-styles',
    'helper',
    [lockedCellIn, lockReader],
    ['sheetState']
  ),
  [LOAD_BOOK]: site('load-book', 'direct', [], ['readWorkbookForLoad']),
  [LOAD_SUBSCRIBE]: site('load-subscribe', 'member-name', [], ['load', 'transact'], LIFECYCLE),
  [HOST_INDEX]: site('host-index', 'helper', HOST_READ, ['execute']),
  [HOST_STYLES]: site('host-styles', 'helper', HOST_LOCK, ['execute']),
  [HOST_BOOK]: site('host-book', 're-export', [], ['execute']),
  [SERVER_INDEX]: site('server-index', 'helper', [...OPEN, ...HOST_READ], ['createServer', 'run']),
  [SERVER_STYLES]: site(
    'server-styles',
    'helper',
    [...OPEN, ...HOST_LOCK],
    ['createServer', 'run']
  ),
  [SERVER_BOOK]: site('server-book', 'helper', OPEN, ['createServer', 'run']),
  [SESSION_SOURCE]: site(
    'session-source',
    'member-name',
    [],
    ['createWorkbookFileSession'],
    LIFECYCLE
  ),
  [TEMPLATE_BOOK]: site('template-book', 'direct', [], ['workbookFromTemplate']),
  [TEMPLATE_RESETS_BOOK]: site(
    'template-resets-book',
    'helper',
    [formulaInResets],
    ['workbookFromTemplate']
  ),
  [TEMPLATE_SHEET]: site('template-sheet', 'helper', [formulaInResets], ['workbookFromTemplate']),
  [SAVE_ROUTE]: {
    label: `${OWNER}.site.save-route`,
    kind: 'route',
    adapters: CORE,
    states: ['editable'],
    calls: ['load', 'save'],
  },
};

/** The label of a site ID, or a constant for an ID that the list does not hold. */
export const labelOf = (id: string): string => SITES[id]?.label ?? `${OWNER}.site.unknown`;

/** Whether a subject ID belongs to a caller outside the pivot sources that the list owns. */
export const ownedCaller = (id: string): boolean => OWNED_PREFIXES.some((p) => id.startsWith(p));

/** Whether a subject ID or a `path#symbol` belongs to the report preview sources. */
export function inPivotSources(idOrSymbol: string): boolean {
  const at = idOrSymbol.indexOf(':');
  const rest =
    idOrSymbol.startsWith('consumer:') || idOrSymbol.startsWith('dynamic:')
      ? idOrSymbol.slice(at + 1)
      : idOrSymbol;
  return rest.startsWith(`${PIVOT_DIR}/`);
}
