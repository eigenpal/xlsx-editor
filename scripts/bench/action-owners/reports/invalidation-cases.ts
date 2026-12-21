// The executed checks of the save copy invalidation (`pivot-invalidation.ts`, change
// `workbook-pivot-tables`, task 1.4; design, "Standalone and connected saves"). Each case gives
// `pivotCacheInvalidations` a revision and the package that the session opened, and fixes the ops
// and the work before the run, worked out by hand from the workbooks and the rules of the module.
//
// ECMA-376 Part 1, 18.10.1.67: `x:pivotCacheDefinition/@invalid` (`CT_PivotCacheDefinition`)
// states that a cache needs a refresh. An op names a cache definition part to flag. "Changed"
// compares content, not part identity: a second read of the same bytes flags nothing. A shared
// string cell (`@t="s"`, `ST_CellType`, 18.18.11) in the source compares the `x:si` item
// (18.4.8) that its index names in each revision's own table (`x:sst`, 18.4.9).

import { WorkbookDocumentStore } from '../../../../packages/core/src/store/index.ts';
import type { XlsxPackage } from '../../../../packages/core/src/store/package/package.ts';
import type { WorkbookOp } from '../../../../packages/core/src/store/store/ops.ts';
import { workbookIndex } from '../../../../packages/core/src/store/workbook/workbook-index.ts';
import { aliasedSheetWorked, REPORT_CACHE_PART, reportBook, WORKED_REPORT_PART } from './books.ts';
import {
  num,
  SALES_CACHE,
  WORKED,
  withoutWorkbook,
  withStringsOf,
  type SourceRuntime,
} from './cases.ts';
import type { Call, OwnerCase } from './engine.ts';
import {
  INVALID_BOOK,
  INVALID_OPENED,
  INVALID_STRINGS_CURRENT,
  INVALID_STRINGS_OPENED,
} from './sites.ts';

type Case = OwnerCase<SourceRuntime>;

const flag = (part: string) => [{ op: 'invalidatePivotCache', part }];

/** The ops after `ops` in a session that opened `pkg`. */
function afterEdit(pkg: XlsxPackage, ops: readonly WorkbookOp[], call: Call, rt: SourceRuntime) {
  const store = new WorkbookDocumentStore(pkg);
  const result = call('transact', (o: readonly WorkbookOp[]) => store.transact(o))(ops);
  if (!result.ok) throw new Error('a session edit was refused');
  return call('pivotCacheInvalidations', rt.pivotCacheInvalidations)(store.package, pkg);
}

const invalidations = (pkg: XlsxPackage, opened: XlsxPackage, call: Call, rt: SourceRuntime) =>
  call('pivotCacheInvalidations', rt.pivotCacheInvalidations)(pkg, opened);

/**
 * The ops for a second read of the bytes of `opened`, and the reads of the part of `Report` that
 * they make. The index of the second read is built first, as the save reads it before the ops,
 * so only the reads of the content check count.
 */
function reportPartReads(opened: XlsxPackage, again: XlsxPackage, call: Call, rt: SourceRuntime) {
  let reads = 0;
  const parts = new Map(again.parts);
  const get = parts.get.bind(parts);
  parts.get = (name: string) => {
    if (name === WORKED_REPORT_PART) reads += 1;
    return get(name);
  };
  const pkg: XlsxPackage = { parts };
  workbookIndex(pkg);
  reads = 0;
  const ops = invalidations(pkg, opened, call, rt);
  return { ops, reads };
}

const BOTH = [INVALID_BOOK, INVALID_OPENED];
const STRINGS = [...BOTH, INVALID_STRINGS_OPENED, INVALID_STRINGS_CURRENT];
const LABELS = { labelsInSource: true } as const;

/** Every invalidation case. */
export const INVALIDATION_CASES: readonly Case[] = [
  {
    // A session edit of the source cell `Data!C2`: the content check stops at the first sheet,
    // and the walk of the 12 source cells of the new revision finds the change.
    check: 'reports.invalid.source-edit',
    ids: BOTH,
    books: [WORKED],
    expected: {
      result: flag(SALES_CACHE),
      work: { sheetPartsChecked: 1, comparedCells: 12, recordsPartsRead: 0 },
    },
    run: ([pkg], call, rt) => afterEdit(pkg!, [num('Data', 'C2', 25)], call, rt),
  },
  {
    // A session edit outside the source (`Data!E9`): the content changed, both walks of the
    // source visit 12 cells each with no difference, and the 12 source cells hold no formula.
    check: 'reports.invalid.outside',
    ids: BOTH,
    books: [WORKED],
    expected: {
      result: [],
      work: { sheetPartsChecked: 1, comparedCells: 36, recordsPartsRead: 0 },
    },
    run: ([pkg], call, rt) => afterEdit(pkg!, [num('Data', 'E9', 1)], call, rt),
  },
  {
    // A second read of the same bytes: other objects, the same content in the workbook part and
    // both sheets, so no pivot part is read.
    check: 'reports.invalid.reread',
    ids: BOTH,
    books: [WORKED, WORKED],
    expected: { result: [], work: { sheetPartsChecked: 2, comparedCells: 0, cachePartsRead: 0 } },
    run: ([opened, pkg], call, rt) =>
      call('pivotCacheInvalidations', rt.pivotCacheInvalidations)(pkg!, opened!),
  },
  {
    // The opened package has no workbook part: no opened index, so the content counts as
    // changed and the source has no old revision. The cache is flagged with no walk.
    check: 'reports.invalid.opened-no-workbook',
    ids: [INVALID_OPENED],
    books: [WORKED, WORKED],
    expected: {
      result: flag(SALES_CACHE),
      work: { sheetPartsChecked: 0, comparedCells: 0 },
    },
    run: ([opened, pkg], call, rt) =>
      call('pivotCacheInvalidations', rt.pivotCacheInvalidations)(pkg!, withoutWorkbook(opened!)),
  },
  {
    // The package to save has no workbook part: no index, so no op and no read.
    check: 'reports.invalid.no-workbook',
    ids: [INVALID_BOOK],
    books: [WORKED],
    expected: { result: [], work: { sheetPartsChecked: 0, cachePartsRead: 0 } },
    run: ([pkg], call, rt) =>
      call('pivotCacheInvalidations', rt.pivotCacheInvalidations)(withoutWorkbook(pkg!), pkg!),
  },
  {
    // The source labels `Data!A2` and `Data!A3` name other indexes of another table order, and
    // the same items: the sheet content changed, the source did not. Both walks visit the six
    // source cells, and the formula check walks them once more.
    check: 'reports.invalid.strings-same',
    ids: STRINGS,
    books: [reportBook(LABELS), reportBook({ ...LABELS, strings: 'reordered' })],
    expected: { result: [], work: { sheetPartsChecked: 1, comparedCells: 18 } },
    run: ([opened, pkg], call, rt) =>
      call('pivotCacheInvalidations', rt.pivotCacheInvalidations)(pkg!, opened!),
  },
  {
    // `Data!A3` names a new third item, `North`, in place of `West`: the walk of the new
    // revision finds the change, so the old one is not walked.
    check: 'reports.invalid.strings-moved',
    ids: STRINGS,
    books: [reportBook(LABELS), reportBook({ ...LABELS, strings: 'moved' })],
    expected: {
      result: flag(REPORT_CACHE_PART),
      work: { sheetPartsChecked: 1, comparedCells: 6 },
    },
    run: ([opened, pkg], call, rt) =>
      call('pivotCacheInvalidations', rt.pivotCacheInvalidations)(pkg!, opened!),
  },
  {
    // A copy whose source label `Data!A3` keeps index 1 while the item at index 1 is `North`, not
    // `West`. Both sheets have the content of the opened copy (2 checked), and only the table
    // differs, so the source is walked: the walk of the 6 source cells finds `A3`.
    check: 'reports.invalid.strings-renamed',
    ids: STRINGS,
    books: [reportBook(LABELS), reportBook({ ...LABELS, strings: 'renamed' })],
    expected: {
      result: flag(REPORT_CACHE_PART),
      work: { sheetPartsChecked: 2, comparedCells: 6 },
    },
    run: ([opened, pkg], call, rt) => invalidations(pkg!, opened!, call, rt),
  },
  {
    // The same table change when the source holds numbers: only the output label `D3` names the
    // changed item. The source is walked twice and checked for a formula (3 x 6), and nothing
    // is flagged: the output is not the source.
    check: 'reports.invalid.strings-output-only',
    ids: BOTH,
    books: [reportBook(), reportBook({ strings: 'renamed' })],
    expected: { result: [], work: { sheetPartsChecked: 2, comparedCells: 18 } },
    run: ([opened, pkg], call, rt) => invalidations(pkg!, opened!, call, rt),
  },
  {
    // A session revision that shares every part with the opened package except the table, whose
    // item 1 is `North`: the 2 sheets are the same objects, the table differs, and the walk of
    // the source finds `Data!A3`.
    check: 'reports.invalid.strings-session',
    ids: STRINGS,
    books: [reportBook(LABELS), reportBook({ ...LABELS, strings: 'renamed' })],
    expected: {
      result: flag(REPORT_CACHE_PART),
      work: { sheetPartsChecked: 2, comparedCells: 6 },
    },
    run: ([opened, renamed], call, rt) =>
      invalidations(withStringsOf(opened!, renamed!), opened!, call, rt),
  },
  {
    // A control: the same construction with a table of the same content from a second read.
    // The content check finds no difference, so no source cell is compared.
    check: 'reports.invalid.strings-session-same',
    ids: BOTH,
    books: [reportBook(LABELS), reportBook(LABELS)],
    expected: { result: [], work: { sheetPartsChecked: 2, comparedCells: 0, cachePartsRead: 0 } },
    run: ([opened, again], call, rt) =>
      invalidations(withStringsOf(opened!, again!), opened!, call, rt),
  },
  {
    // An edit outside the source (`Data!E9`) with a report that relates to two parts of the
    // cache relationship type: its cache is not certain, so both related parts and the one part
    // that the workbook lists for `@cacheId` 1 are candidates (1 entry). The related part that
    // is not a pivot cache definition is left out, so only the cache is flagged. The source is
    // walked twice and checked for a formula (3 x 6).
    check: 'reports.invalid.stray-related',
    ids: BOTH,
    books: [reportBook({ strayCache: true })],
    expected: {
      result: flag(REPORT_CACHE_PART),
      work: { sheetPartsChecked: 1, comparedCells: 18, candidateEntries: 1 },
    },
    run: ([pkg], call, rt) => afterEdit(pkg!, [num('Data', 'E9', 1)], call, rt),
  },
  {
    // A second read of a workbook whose sheet entries `Report` and `Alias` name one part. The
    // content check visits the 3 sheet entries, and compares the shared part once: 1 read of
    // it. Nothing changed, so no cache is read and nothing is flagged.
    check: 'reports.invalid.alias-sheet',
    ids: BOTH,
    books: [aliasedSheetWorked, aliasedSheetWorked],
    expected: {
      result: { ops: [], reads: 1 },
      work: { sheetPartsChecked: 3, comparedCells: 0, cachePartsRead: 0 },
    },
    run: ([opened, again], call, rt) => reportPartReads(opened!, again!, call, rt),
  },
  {
    // The control: the worked case with no alias visits 2 sheet entries, with the same 1 read.
    check: 'reports.invalid.alias-free',
    ids: BOTH,
    books: [WORKED, WORKED],
    expected: {
      result: { ops: [], reads: 1 },
      work: { sheetPartsChecked: 2, comparedCells: 0, cachePartsRead: 0 },
    },
    run: ([opened, again], call, rt) => reportPartReads(opened!, again!, call, rt),
  },
  {
    // The control: the same edit with one related part, which is the listed cache. The cache is
    // certain and its source did not change: no flag, and no candidate walk.
    check: 'reports.invalid.bound-outside',
    ids: BOTH,
    books: [reportBook()],
    expected: {
      result: [],
      work: { sheetPartsChecked: 1, comparedCells: 18, candidateEntries: 0 },
    },
    run: ([pkg], call, rt) => afterEdit(pkg!, [num('Data', 'E9', 1)], call, rt),
  },
];
