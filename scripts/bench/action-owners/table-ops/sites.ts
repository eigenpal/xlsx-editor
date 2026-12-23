// The sites of the table ops (change `workbook-table-editing`, task 2.1) that the action
// inventory lists, and the store sites that the table ops changed: the stage of a transaction,
// which now runs the table guard, and the protection refusal, which now refuses a table op on a
// protected sheet. Each site names the calls or counters that every record of it must show.

import type { Adapter } from '../../action-inventory/index.ts';

/** The owner name: every check ID starts with it. */
export const OWNER = 'table-ops';

/** One site that the checks cover, as the inventory must list it. */
export interface Site {
  /** A constant label for errors. It names no path. */
  readonly label: string;
  readonly kind: 'consumer';
  readonly adapters: readonly Adapter[];
  readonly states: readonly ['active'];
  /** The calls or counters that every record of the site must show as nonzero. */
  readonly calls: readonly string[];
}

const STORE = 'consumer:packages/core/src/store';
const id = (file: string, symbol: string, reader: string, n: number) =>
  `${STORE}/${file}#${symbol}:store.${reader}:${n}`;

const APPLY = 'table-edit/apply.ts';
const GUARD = 'table-edit/header-guard.ts';
const HEADERS = 'table-edit/validate-headers.ts';
const RANGE = 'table-edit/validate-range.ts';
const SORT = 'table-edit/sort.ts';
const FILTER = 'table-edit/filter.ts';
const FILTER_SCOPE = 'table-edit/filter-scope.ts';
const LIST_FILTER = 'table-edit/worksheet-filter.ts';
const PROTECT = 'store/sheet-protection.ts';

export const APPLY_ONE = id(APPLY, 'applyOne', 'workbookIndex', 1);
export const APPLY_TABLE_OP = id(APPLY, 'applyTableOp', 'workbookIndex', 1);
export const SORT_BOOK = id(SORT, 'sortRecords', 'workbookIndex', 1);
export const SORT_KEYS = id(SORT, 'sortRecords', 'sheetIndex', 1);
export const SORT_STRINGS = id('table-edit/sort-keys.ts', 'keyContext', 'sharedStringItems', 1);
export const SORT_SCAN = id(
  'table-edit/sort-scan.ts',
  'workbookReferenceRejection',
  'sheetIndex',
  1
);
/** The second cell index read of sortRecords goes through moved. */
export const SORT_MOVE = id(SORT, 'sortRecords', 'sheetIndex', 2);
export const MOVED = id(SORT, 'moved', 'sheetIndex', 1);
export const FILTER_GUARD = id(FILTER, 'sheetBlocker', 'sheetIndex', 1);
export const FILTER_APPLY_GUARD = id(FILTER, 'applyFilterOp', 'sheetIndex', 1);
export const FILTER_APPLY_SHEET = id(FILTER, 'applyFilterOp', 'sheetIndex', 2);
export const FILTER_CHANGES = id(FILTER, 'visibilityChanges', 'workbookIndex', 1);
export const FILTER_APPLY_BOOK = id(FILTER, 'applyFilterOp', 'workbookIndex', 1);
/** The worksheet filter: the sheet list, the index problems, and the rows after the filter edit. */
export const LIST_FILTER_BOOK = id(LIST_FILTER, 'applyOne', 'workbookIndex', 1);
export const LIST_FILTER_PROBLEM = id(LIST_FILTER, 'applyOne', 'sheetIndex', 1);
export const LIST_FILTER_ROWS = id(LIST_FILTER, 'applyOne', 'sheetIndex', 2);
/** The worksheet of an op or of the reader, by `worksheetOf`, and the reader of hidden records. */
export const LIST_SHEET_BOOK = id(LIST_FILTER, 'worksheetOf', 'workbookIndex', 1);
export const LIST_SHEET_CELLS = id(LIST_FILTER, 'worksheetOf', 'sheetIndex', 1);
export const LIST_ROWS_BOOK = id(LIST_FILTER, 'worksheetRowVisibility', 'workbookIndex', 1);
export const LIST_ROWS_SHEET = id(LIST_FILTER, 'worksheetRowVisibility', 'sheetIndex', 1);
/** The reader of the distinct values of a worksheet filter. */
export const LIST_ITEMS_BOOK = id(LIST_FILTER, 'worksheetFilterItems', 'workbookIndex', 1);
export const LIST_ITEMS_SHEET = id(LIST_FILTER, 'worksheetFilterItems', 'sheetIndex', 1);
/** The rows of a worksheet filter, in the module of the table filter. */
export const LIST_FILTER_CHANGES = id(FILTER, 'filteredSheet', 'workbookIndex', 1);
export const LIST_FILTER_OP_BOOK = id(LIST_FILTER, 'applyWorksheetFilterOp', 'workbookIndex', 1);
export const LIST_FILTER_OP_SHEET = id(LIST_FILTER, 'applyWorksheetFilterOp', 'sheetIndex', 1);
export const FILTER_GROW = id(FILTER, 'filterRowsRejection', 'sheetIndex', 1);
export const FILTER_REMOVE = id(FILTER_SCOPE, 'filterRemovalRejection', 'sheetIndex', 1);
/** The sheet position that a built-in name can give, for the filter flag of the file. */
export const FILTER_FLAG = id(FILTER_SCOPE, 'onlyAutoFilters', 'workbookIndex', 1);
export const FILTER_READ_GUARD = id(FILTER, 'readTable', 'sheetIndex', 1);
export const FILTER_READ_SHEET = id(FILTER, 'readTable', 'sheetIndex', 2);
export const FILTER_READ_BOOK = id(FILTER, 'readTable', 'workbookIndex', 1);
export const SUMMARY_SHEET = id(FILTER, 'filterSummary', 'sheetIndex', 1);
export const SUMMARY_BOOK = id(FILTER, 'filterSummary', 'workbookIndex', 1);
export const ITEMS_SHEET = id(FILTER, 'TableFilterPages.read', 'sheetIndex', 1);
export const ITEMS_BOOK = id(FILTER, 'TableFilterPages.read', 'workbookIndex', 1);
export const VISIBILITY_SHEET = id(FILTER, 'tableRowVisibility', 'sheetIndex', 1);
export const VISIBILITY_BOOK = id(FILTER, 'tableRowVisibility', 'workbookIndex', 1);
export const CREATE = id(APPLY, 'createTable', 'workbookIndex', 1);
export const ROWS_OLD = id(GUARD, 'rowsChanged', 'sheetIndex', 1);
export const ROWS_NEW = id(GUARD, 'rowsChanged', 'sheetIndex', 2);
export const GUARD_SITE = id(GUARD, 'tableGuardRejection', 'sheetIndex', 1);
export const REFS_SHEET = id(
  'table-edit/references.ts',
  'tableReferenceRejection',
  'sheetIndex',
  1
);
export const REFS_BOOK = id(
  'table-edit/references.ts',
  'tableReferenceRejection',
  'workbookIndex',
  1
);
export const RESOLVE = id('table-edit/resolve.ts', 'resolveTable', 'workbookIndex', 1);
export const EDIT_OLD = id(HEADERS, 'headerEditRejection', 'sheetIndex', 1);
export const EDIT_NEW = id(HEADERS, 'headerEditRejection', 'sheetIndex', 2);
export const EDIT_STYLES = id(HEADERS, 'headerEditRejection', 'styleLists', 1);
export const EDIT_BOOK = id(HEADERS, 'headerEditRejection', 'workbookIndex', 1);
export const NAMES_SHEET = id(HEADERS, 'headerNames', 'sheetIndex', 1);
export const NAMES_STYLES = id(HEADERS, 'headerNames', 'styleLists', 1);
export const NAMES_BOOK = id(HEADERS, 'headerNames', 'workbookIndex', 1);
export const TEXT_STYLES = id(HEADERS, 'headerText', 'styleLists', 1);
export const TEXT_STRINGS = id(HEADERS, 'headerText', 'workbookIndex', 1);
export const TEXT_FORMAT = id(HEADERS, 'headerText', 'workbookIndex', 2);
export const HEADER_SHEET = id(HEADERS, 'worksheetIndex', 'sheetIndex', 1);
export const NAME = id('table-edit/validate-name.ts', 'tableNameRejection', 'workbookIndex', 1);
export const EMPTY_ROWS = id(RANGE, 'emptyRowsRejection', 'sheetIndex', 1);
export const LABEL = id(RANGE, 'sheetLabel', 'workbookIndex', 1);
export const RANGE_SITE = id(RANGE, 'tableRangeRejection', 'sheetIndex', 1);
export const RANGE_SHEET = id(RANGE, 'worksheet', 'sheetIndex', 1);
/** The cell index reads of `listBlocker`, direct and through each caller. */
export const LIST_BLOCKER = id(APPLY, 'listBlocker', 'sheetIndex', 1);
export const LIST_CREATE = id(APPLY, 'createTable', 'sheetIndex', 1);
export const LIST_ONE_CREATE = id(APPLY, 'applyOne', 'sheetIndex', 1);
export const LIST_ONE = id(APPLY, 'applyOne', 'sheetIndex', 2);
export const LIST_TABLE_OP = id(APPLY, 'applyTableOp', 'sheetIndex', 1);
/** `headerCellsChanged`: the header row through `rowsChanged`, then the cells before and after. */
export const CELLS_ROWS = id(GUARD, 'headerCellsChanged', 'sheetIndex', 1);
export const CELLS_OLD = id(GUARD, 'headerCellsChanged', 'sheetIndex', 2);
export const CELLS_NEW = id(GUARD, 'headerCellsChanged', 'sheetIndex', 3);
/**
 * The table guard, by its calls in source order: `wrappedRejection` (`GUARD_SITE`, :1),
 * `headerCellsChanged` for a table with ambiguous columns (:2), and `rowsChanged` (:3).
 */
export const GUARD_AMBIGUOUS = id(GUARD, 'tableGuardRejection', 'sheetIndex', 2);
export const GUARD_ROWS = id(GUARD, 'tableGuardRejection', 'sheetIndex', 3);
export const WRAPPED = id(GUARD, 'wrappedRejection', 'sheetIndex', 1);
export const STAGE = `${STORE}/store/document-store.ts#WorkbookDocumentStore.#stage:store.touchedPartViolation:1`;
export const LOCK_FORMAT = id(PROTECT, 'refusalOf', 'sheetIndex', 1);
export const LOCK_VALUE = id(PROTECT, 'refusalOf', 'sheetIndex', 2);
export const LOCK_BOOK = id(PROTECT, 'refusalOf', 'workbookIndex', 1);
export const LOCK_SHEET = id(PROTECT, 'refusalOf', 'workbookIndex', 2);
/** The sheet list check of every table op (`workbookBlocker`), and the read of `createTable`. */
export const BOOK_BLOCKER = id(APPLY, 'workbookBlocker', 'workbookIndex', 1);
export const APPLY_ONE_CREATE = id(APPLY, 'applyOne', 'workbookIndex', 2);
/**
 * `headerText` by its calls in source order: the inline string through `shown` (styles :1, book
 * :1), the shared string table (book :2), the shared string through `shown` (styles :2, book
 * :3), the `str` text through `shown` (styles :3, book :4), and the number through
 * `showsNumber` (styles :4, book :5).
 */
export const TEXT_SHARED_STYLES = id(HEADERS, 'headerText', 'styleLists', 2);
export const TEXT_SHARED_BOOK = id(HEADERS, 'headerText', 'workbookIndex', 3);
export const TEXT_STR_STYLES = id(HEADERS, 'headerText', 'styleLists', 3);
export const TEXT_STR_BOOK = id(HEADERS, 'headerText', 'workbookIndex', 4);
export const TEXT_NUMBER_STYLES = id(HEADERS, 'headerText', 'styleLists', 4);
export const TEXT_NUMBER_BOOK = id(HEADERS, 'headerText', 'workbookIndex', 5);
/** The number format of a cell (`numberFormat`), and the helpers that ask for it. */
export const FORMAT_STYLES = id(HEADERS, 'numberFormat', 'styleLists', 1);
export const FORMAT_BOOK = id(HEADERS, 'numberFormat', 'workbookIndex', 1);
export const SHOWN_STYLES = id(HEADERS, 'shown', 'styleLists', 1);
export const SHOWN_BOOK = id(HEADERS, 'shown', 'workbookIndex', 1);
export const SHOWS_TEXT_STYLES = id(HEADERS, 'showsText', 'styleLists', 1);
export const SHOWS_TEXT_BOOK = id(HEADERS, 'showsText', 'workbookIndex', 1);
export const SHOWS_NUMBER_STYLES = id(HEADERS, 'showsNumber', 'styleLists', 1);
export const SHOWS_NUMBER_BOOK = id(HEADERS, 'showsNumber', 'workbookIndex', 1);
/**
 * `sameNumberFormat` by its calls in source order: the styles part of `after` (book :1) and of
 * `before` (book :2), then `numberFormat` of the cell before (styles :1, book :3) and after
 * (styles :2, book :4).
 */
export const SAME_AFTER_BOOK = id(HEADERS, 'sameNumberFormat', 'workbookIndex', 1);
export const SAME_BEFORE_BOOK = id(HEADERS, 'sameNumberFormat', 'workbookIndex', 2);
export const SAME_BEFORE_STYLES = id(HEADERS, 'sameNumberFormat', 'styleLists', 1);
export const SAME_BEFORE_FORMAT = id(HEADERS, 'sameNumberFormat', 'workbookIndex', 3);
export const SAME_AFTER_STYLES = id(HEADERS, 'sameNumberFormat', 'styleLists', 2);
export const SAME_AFTER_FORMAT = id(HEADERS, 'sameNumberFormat', 'workbookIndex', 4);

const site = (label: string, calls: readonly string[]): Site => ({
  label: `${OWNER}.site.${label}`,
  kind: 'consumer',
  adapters: ['core'],
  states: ['active'],
  calls,
});

/** An op through `applyOps`, counted by `applyTableOp` as applied or refused. */
const OP = ['applyOps', 'tableOps'];
/** A transaction through the store, whose stage checks the touched parts. */
const STAGED = ['transact', 'touchedPartChecks'];
/** The table guard, called directly with two revisions. */
const GUARDED = ['tableGuardRejection', 'guardSheets'];
/** An op that reads the cell index of its sheet in `listBlocker`. */
const LISTED = [...OP, 'sheetIndexBuilds'];
/** The table guard of a transaction, on a sheet with one table. */
const STAGE_GUARD = ['transact', 'guardSheets', 'guardTables'];
/** The guard of a table list inside Markup Compatibility content. */
const WRAPPED_GUARD = ['guardSheets', 'guardTables', 'guardWrapped'];

/** A header read of a new table, through `applyOps`. */
const HEADER_OP = [...OP, 'headerCellsRead'];
/** The guard of a wrapped table list, which compares the header cells of each table. */
const SAME_GUARD = ['transact', ...WRAPPED_GUARD, 'guardHeaderCells'];
const SORT_READ = ['transact', 'tableOps', 'sortRecords', 'sortKeyCells'];
const SORT_MOVED = [...SORT_READ, 'sortRowsMoved'];
const FILTER_OP = ['transact', 'tableOps', 'sheetIndexBuilds'];
const FILTER_ROWS = [...FILTER_OP, 'filterRows'];
const ITEMS = ['tableFilterItems', 'sheetIndexBuilds'];
const VISIBILITY = ['tableRowVisibility', 'sheetIndexBuilds'];
const LIST_ROWS = ['worksheetRowVisibility', 'sheetIndexBuilds'];
const LIST_ITEMS = ['worksheetFilterItems', 'sheetIndexBuilds'];

/** The fixed sites, with the calls that every record of each must show. */
export const SITES: Readonly<Record<string, Site>> = {
  [FILTER_GUARD]: site('filter-guard', ['sheetIndexBuilds']),
  [FILTER_APPLY_GUARD]: site('filter-apply-guard', FILTER_OP),
  [FILTER_APPLY_SHEET]: site('filter-apply-sheet', FILTER_ROWS),
  [FILTER_CHANGES]: site('filter-changes', FILTER_ROWS),
  [FILTER_APPLY_BOOK]: site('filter-apply-book', FILTER_ROWS),
  [LIST_FILTER_CHANGES]: site('list-filter-changes', FILTER_ROWS),
  [LIST_FILTER_BOOK]: site('list-filter-book', FILTER_OP),
  [LIST_FILTER_PROBLEM]: site('list-filter-problem', FILTER_OP),
  [LIST_FILTER_ROWS]: site('list-filter-rows', FILTER_ROWS),
  [LIST_FILTER_OP_BOOK]: site('list-filter-op-book', FILTER_OP),
  [LIST_FILTER_OP_SHEET]: site('list-filter-op-sheet', FILTER_OP),
  [LIST_SHEET_BOOK]: site('list-sheet-book', ['sheetIndexBuilds']),
  [LIST_SHEET_CELLS]: site('list-sheet-cells', ['sheetIndexBuilds']),
  [LIST_ROWS_BOOK]: site('list-rows-book', LIST_ROWS),
  [LIST_ROWS_SHEET]: site('list-rows-sheet', LIST_ROWS),
  [LIST_ITEMS_BOOK]: site('list-items-book', LIST_ITEMS),
  [LIST_ITEMS_SHEET]: site('list-items-sheet', LIST_ITEMS),
  [FILTER_GROW]: site('filter-grow', FILTER_OP),
  [FILTER_REMOVE]: site('filter-remove', FILTER_OP),
  [FILTER_FLAG]: site('filter-flag', FILTER_ROWS),
  [FILTER_READ_GUARD]: site('filter-read-guard', ['sheetIndexBuilds']),
  [FILTER_READ_SHEET]: site('filter-read-sheet', ['sheetIndexBuilds']),
  [FILTER_READ_BOOK]: site('filter-read-book', ['sheetIndexBuilds']),
  [SUMMARY_SHEET]: site('summary-sheet', ITEMS),
  [SUMMARY_BOOK]: site('summary-book', [...ITEMS, 'filterSummaryBuilds', 'filterItemCells']),
  [ITEMS_SHEET]: site('items-sheet', ITEMS),
  [ITEMS_BOOK]: site('items-book', [...ITEMS, 'filterSummaryBuilds', 'filterItemCells']),
  [VISIBILITY_SHEET]: site('visibility-sheet', VISIBILITY),
  [VISIBILITY_BOOK]: site('visibility-book', [...VISIBILITY, 'visibilityRows']),
  [SORT_BOOK]: site('sort-book', SORT_READ),
  [SORT_KEYS]: site('sort-keys', SORT_READ),
  [SORT_STRINGS]: site('sort-strings', [...SORT_READ, 'sharedListBuilds', 'sharedListVisits']),
  [SORT_SCAN]: site('sort-scan', [...SORT_READ, 'sortReferenceTexts']),
  [SORT_MOVE]: site('sort-move', SORT_MOVED),
  [MOVED]: site('moved', SORT_MOVED),
  [APPLY_ONE]: site('apply-one', OP),
  [APPLY_TABLE_OP]: site('apply-table-op', OP),
  [CREATE]: site('create-table', OP),
  [RESOLVE]: site('resolve-table', OP),
  [NAME]: site('table-name', [...OP, 'namesCompared']),
  [RANGE_SITE]: site('table-range', [...OP, 'rangeTablesCompared']),
  [RANGE_SHEET]: site('range-worksheet', OP),
  [LABEL]: site('sheet-label', OP),
  [EMPTY_ROWS]: site('empty-rows', OP),
  [NAMES_SHEET]: site('header-names-sheet', [...OP, 'headerCellsRead']),
  [NAMES_STYLES]: site('header-names-styles', [...OP, 'headerCellsRead']),
  [NAMES_BOOK]: site('header-names-book', [...OP, 'headerCellsRead']),
  [HEADER_SHEET]: site('header-worksheet', [...OP, 'headerCellsRead']),
  [TEXT_STYLES]: site('header-text-styles', ['headerCellsRead']),
  [TEXT_STRINGS]: site('header-text-strings', ['headerCellsRead']),
  [TEXT_FORMAT]: site('header-text-format', ['headerCellsRead']),
  [REFS_SHEET]: site('references-sheet', [...OP, 'referenceFormulas']),
  [REFS_BOOK]: site('references-book', [...OP, 'referenceFormulas']),
  [GUARD_SITE]: site('guard', WRAPPED_GUARD),
  [ROWS_OLD]: site('guard-rows-before', GUARDED),
  [ROWS_NEW]: site('guard-rows-after', GUARDED),
  [EDIT_OLD]: site('header-edit-before', ['headerTablesChecked', 'headerCellsCompared']),
  [EDIT_NEW]: site('header-edit-after', ['headerTablesChecked', 'headerCellsCompared']),
  [EDIT_STYLES]: site('header-edit-styles', ['headerTablesChecked', 'headerCellsCompared']),
  [EDIT_BOOK]: site('header-edit-book', ['headerTablesChecked', 'headerCellsCompared']),
  [STAGE]: site('stage', STAGED),
  [LIST_BLOCKER]: site('list-blocker', LISTED),
  [LIST_CREATE]: site('list-blocker-create', LISTED),
  [LIST_ONE_CREATE]: site('list-blocker-apply-create', LISTED),
  [LIST_ONE]: site('list-blocker-apply', LISTED),
  [LIST_TABLE_OP]: site('list-blocker-table-op', LISTED),
  [CELLS_ROWS]: site('header-cells-rows', ['guardSheets', 'guardTables']),
  [CELLS_OLD]: site('header-cells-before', ['guardSheets', 'guardTables']),
  [CELLS_NEW]: site('header-cells-after', ['guardSheets', 'guardTables']),
  [GUARD_AMBIGUOUS]: site('guard-ambiguous-columns', STAGE_GUARD),
  [GUARD_ROWS]: site('guard-rows', ['guardSheets', 'guardTables']),
  [WRAPPED]: site('guard-wrapped', WRAPPED_GUARD),
  [LOCK_FORMAT]: site('lock-format', ['applyOps', 'protectionReads']),
  [LOCK_VALUE]: site('lock-value', ['applyOps', 'protectionReads']),
  [LOCK_BOOK]: site('lock-workbook', ['applyOps']),
  [LOCK_SHEET]: site('lock-sheet', ['applyOps', 'protectionReads']),
  [BOOK_BLOCKER]: site('workbook-blocker', OP),
  [APPLY_ONE_CREATE]: site('apply-one-create', OP),
  [TEXT_SHARED_STYLES]: site('header-text-shared-styles', HEADER_OP),
  [TEXT_SHARED_BOOK]: site('header-text-shared-book', HEADER_OP),
  [TEXT_STR_STYLES]: site('header-text-str-styles', HEADER_OP),
  [TEXT_STR_BOOK]: site('header-text-str-book', HEADER_OP),
  [TEXT_NUMBER_STYLES]: site('header-text-number-styles', HEADER_OP),
  [TEXT_NUMBER_BOOK]: site('header-text-number-book', HEADER_OP),
  [FORMAT_STYLES]: site('number-format-styles', HEADER_OP),
  [FORMAT_BOOK]: site('number-format-book', HEADER_OP),
  [SHOWN_STYLES]: site('shown-styles', HEADER_OP),
  [SHOWN_BOOK]: site('shown-book', HEADER_OP),
  [SHOWS_TEXT_STYLES]: site('shows-text-styles', HEADER_OP),
  [SHOWS_TEXT_BOOK]: site('shows-text-book', HEADER_OP),
  [SHOWS_NUMBER_STYLES]: site('shows-number-styles', HEADER_OP),
  [SHOWS_NUMBER_BOOK]: site('shows-number-book', HEADER_OP),
  [SAME_AFTER_BOOK]: site('same-format-after-book', SAME_GUARD),
  [SAME_BEFORE_BOOK]: site('same-format-before-book', SAME_GUARD),
  [SAME_BEFORE_STYLES]: site('same-format-before-styles', SAME_GUARD),
  [SAME_BEFORE_FORMAT]: site('same-format-before', SAME_GUARD),
  [SAME_AFTER_STYLES]: site('same-format-after-styles', SAME_GUARD),
  [SAME_AFTER_FORMAT]: site('same-format-after', SAME_GUARD),
};
