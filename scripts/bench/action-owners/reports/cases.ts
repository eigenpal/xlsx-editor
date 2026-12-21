// The executed checks of the report preview sites (change `workbook-pivot-tables`, tasks 1.3 and
// 1.4; work check `report.preview` of `openspec/changes/workbook-pro-modules/work-checks.md`).
// Each case runs checked production functions on generated workbooks, and fixes its result and
// its work before the run. The expected values come from the content of the workbooks and the
// rules that the sources state, worked out by hand, not from an earlier run. Every site has
// cases with different outcomes: a positive case, and a refusal, a fault control, or a stale
// result.
//
// A session edit runs through `WorkbookDocumentStore.transact`, the only write path of the
// store. A reopened copy is a second read of other bytes, compared with the opened package.
//
// The box `D2:E3` is `[1, 3, 2, 4]`: the 0-based top row, left column, bottom row, and right
// column. ECMA-376 citations for the workbook content are in `books.ts`.

import { PIVOT_REPORT_CASES, buildPivotWorkbook } from '../../../fixtures/pivot-report-cases.ts';
import { WorkbookDocumentStore } from '../../../../packages/core/src/store/index.ts';
import { openAutomationHost } from '../../../../packages/core/src/automation/host.ts';
import { createXlsxEditor } from '../../../../packages/core/src/editor/create-editor.ts';
import { createWorkbookFileSession } from '../../../../packages/core/src/editor/file-session.ts';
import { workbookFromTemplate } from '../../../../packages/core/src/store/file/new-workbook.ts';
import { sheetState } from '../../../../packages/core/src/editor/editor-model.ts';
import { pivotNoticeWorkTestRecorder } from '../../../../packages/core/src/editor/pivot-feedback.ts';
import { readWorkbookForLoad } from '../../../../packages/core/src/editor/load-steps.ts';
import { pivotCacheInvalidations } from '../../../../packages/core/src/store/pivot/pivot-invalidation.ts';
import { createServer } from '../../../../packages/editor-api/src/runtime/server.ts';
import {
  readXlsx,
  xmlPartOf,
  type XlsxPackage,
} from '../../../../packages/core/src/store/package/package.ts';
import type { XmlPart } from '../../../../packages/core/src/store/package/tree.ts';
import {
  formulaIn,
  rangeChanged,
  sheetIndexProblems,
  storedCellsIn,
} from '../../../../packages/core/src/store/pivot/pivot-cells.ts';
import {
  pivotOutputOwner,
  previewWithBudget,
  type PivotTablePreview,
} from '../../../../packages/core/src/store/pivot/pivot-preview.ts';
import { readPivotCacheRecords } from '../../../../packages/core/src/store/pivot/pivot-records.ts';
import { pivotWorkTestRecorder } from '../../../../packages/core/src/store/pivot/pivot-work.ts';
import type { RangeBox } from '../../../../packages/core/src/store/store/clear-range.ts';
import type { WorkbookOp } from '../../../../packages/core/src/store/store/ops.ts';
import {
  sharedStringItems,
  workbookIndex,
} from '../../../../packages/core/src/store/workbook/workbook-index.ts';
import { sheetIndexTestRecorder } from '../../../../packages/core/src/store/workbook/sheet-index.ts';
import {
  BASE_ROWS,
  CELLS_PART,
  cellsBook,
  decodedNamesWorked,
  EDITED_ROWS,
  FORMULA_AWAY_ROWS,
  FORMULA_CELL_ROWS,
  ORDER_ROWS,
  REMOVED_ROWS,
  renamedBook,
  reorderedBook,
  REPORT_CACHE_PART,
  reportBook,
  SHARED_REF_ROWS,
  WRAPPED_ROWS,
  stringsBook,
} from './books.ts';
import type { Call, OwnerCase, Runtime } from './engine.ts';
import {
  BUILD_OPENED,
  BUILD_STRINGS,
  CACHE_RECORDS,
  FACTS_OPENED,
  FACTS_STRINGS_CURRENT,
  FACTS_STRINGS_OPENED,
  FORMULA_BY_CELL,
  FORMULA_BY_RANGE,
  FORMULA_RANGES,
  INDEX_COUNTED,
  INDEX_PROBLEMS,
  PREVIEW_BOOK,
  PREVIEW_OPENED,
  PREVIEW_STRINGS,
  RANGE_AFTER,
  RANGE_BEFORE,
  STORED_CELLS,
} from './sites.ts';

/** The cell walks of a run: the functions that both the sources and a shipped build hold. */
export interface CellsRuntime extends Runtime {
  readonly storedCellsIn: typeof storedCellsIn;
}

/** The production functions of a source run. A test can put a faulty one in its place. */
export interface SourceRuntime extends CellsRuntime {
  readonly sheetIndexProblems: typeof sheetIndexProblems;
  readonly formulaIn: typeof formulaIn;
  readonly rangeChanged: typeof rangeChanged;
  readonly previewWithBudget: typeof previewWithBudget;
  readonly readPivotCacheRecords: typeof readPivotCacheRecords;
  readonly pivotCacheInvalidations: typeof pivotCacheInvalidations;
  readonly sheetState: typeof sheetState;
  readonly readWorkbookForLoad: typeof readWorkbookForLoad;
  readonly createXlsxEditor: typeof createXlsxEditor;
  readonly openAutomationHost: typeof openAutomationHost;
  readonly createServer: typeof createServer;
  readonly createWorkbookFileSession: typeof createWorkbookFileSession;
  readonly workbookFromTemplate: typeof workbookFromTemplate;
}

/** The work counters of the report preview, the pivot table notice and the sheet index. */
export function sourceCounters(): Readonly<Record<string, number>> {
  const index = sheetIndexTestRecorder();
  const notice = pivotNoticeWorkTestRecorder().snapshot();
  return {
    ...pivotWorkTestRecorder().snapshot(),
    sheetIndexBuilds: index.builds,
    sheetIndexCells: index.cells,
    noticeSummaries: notice.summaries,
    noticeReports: notice.reportsVisited,
    noticeCaches: notice.cachesVisited,
    noticeCacheIds: notice.cacheIdsVisited,
  };
}

/** The runtime of the sources, as the tests and the bench scripts run them. */
export function sourceRuntime(): SourceRuntime {
  return {
    mode: 'source',
    readXlsx,
    counters: sourceCounters,
    storedCellsIn,
    sheetIndexProblems,
    formulaIn,
    rangeChanged,
    previewWithBudget,
    readPivotCacheRecords,
    pivotCacheInvalidations,
    sheetState,
    readWorkbookForLoad,
    createXlsxEditor,
    openAutomationHost,
    createServer,
    createWorkbookFileSession,
    workbookFromTemplate,
  };
}

/** The box `D2:E3`. */
const BOX: RangeBox = [1, 3, 2, 4];
const BUDGET = 100;
/** The budget of `pivotTablePreview`: no case comes near it. */
const PREVIEW_BUDGET = 2_000_000;

export const WORKED = () => buildPivotWorkbook();
export const SALES_CACHE = '/xl/pivotCache/pivotCacheDefinition1.xml';

export function partOf(pkg: XlsxPackage, name: string): XmlPart {
  const part = xmlPartOf(pkg, name);
  if (!part) throw new Error('a generated part is missing');
  return part;
}

/** The shared string items of both packages, read as the preview reads them. */
function tables(before: XlsxPackage, after: XlsxPackage) {
  const items = (pkg: XlsxPackage) => {
    const index = workbookIndex(pkg);
    if (!index) throw new Error('a generated workbook has no index');
    return sharedStringItems(pkg, index);
  };
  return { before: items(before), after: items(after) };
}

/** The package with no workbook part: `workbookIndex` finds no workbook. */
export function withoutWorkbook(pkg: XlsxPackage): XlsxPackage {
  return { ...pkg, parts: new Map([...pkg.parts].filter(([name]) => name !== '/xl/workbook.xml')) };
}

/** The facts of a preview that the sites decide. */
export function previewFacts(p: PivotTablePreview) {
  return {
    tables: p.tables.map((t) => [
      t.name,
      t.sheet,
      t.state,
      t.stale,
      t.storedCells,
      t.problems.map((x) => x.code),
      t.location?.ref ?? null,
      t.cacheId ?? null,
      t.cachePart ?? null,
    ]),
    caches: p.caches.map((x) => [
      x.partName,
      x.cacheIds,
      x.reports,
      x.definition ? [x.definition.records, x.definition.invalid] : (x.failure ?? null),
    ]),
    problems: p.problems.map((x) => [x.code, x.cacheId ?? null]),
  };
}

/** The preview facts, and the owner of cell `A3` (row 2, column 0) on each sheet name. */
function ownedFacts(p: PivotTablePreview, sheets: readonly string[]) {
  const owners = sheets.map((name) => {
    const owner = pivotOutputOwner(p, name, 2, 0);
    return owner === undefined ? null : owner === 'ambiguous' ? owner : owner.name;
  });
  return { ...previewFacts(p), owners };
}

/** A session: the opened package, `ops` through the store, then a preview against the opened. */
function sessionPreview(
  pkg: XlsxPackage,
  ops: readonly WorkbookOp[],
  call: Call,
  rt: SourceRuntime
) {
  const store = new WorkbookDocumentStore(pkg);
  const result = call('transact', (o: readonly WorkbookOp[]) => store.transact(o))(ops);
  if (!result.ok) throw new Error('a session edit was refused');
  return previewFacts(
    call('previewWithBudget', rt.previewWithBudget)(store.package, pkg, PREVIEW_BUDGET)
  );
}

/**
 * A session revision of `opened` that differs only in its shared string table: every other part
 * is the same object, and `x:sst` comes from `other`. A cell can keep its index (`x:v`,
 * `ST_Xstring`, 18.3.1.96) while the item at that index (`x:si`, 18.4.8) changes.
 */
export function withStringsOf(opened: XlsxPackage, other: XlsxPackage): XlsxPackage {
  const name = workbookIndex(opened)?.sharedStringsPart;
  const part = name ? other.parts.get(name) : undefined;
  if (!name || !part) throw new Error('a generated workbook has no shared string table');
  return { parts: new Map(opened.parts).set(name, part) };
}

export const num = (sheet: string, ref: string, value: number): WorkbookOp => ({
  op: 'setCellValue',
  sheet,
  ref,
  value: { type: 'number', value },
});

type Case = OwnerCase<SourceRuntime>;

// ---------------------------------------------------------------- pivot-cells.ts

/** The stored cells inside `D2:E3`, and the cell walks of `pivot-cells.ts`. */
const CELL_CASES: readonly Case[] = [
  {
    // Four of the six cells are inside the box. The walk visits the five cells of rows 2 and 3,
    // `A2` too, and stops at row 5. The cold index holds all six.
    check: 'reports.cells.stored',
    ids: [STORED_CELLS, INDEX_COUNTED],
    books: [cellsBook(BASE_ROWS)],
    expected: {
      result: { count: 4, wrapped: 0, complete: true, left: 95 },
      work: { outputCellsRead: 5, coldIndexCells: 6, sheetIndexBuilds: 1 },
    },
    run([pkg], call, rt) {
      const budget = { left: BUDGET };
      const r = call('storedCellsIn', rt.storedCellsIn)(partOf(pkg!, CELLS_PART), BOX, budget);
      return { ...r, left: budget.left };
    },
  },
  {
    // A budget of 3: `A2`, `D2`, `E2`, then the walk stops before `D3`. Two cells, incomplete.
    check: 'reports.cells.stored-budget',
    ids: [STORED_CELLS, INDEX_COUNTED],
    books: [cellsBook(BASE_ROWS)],
    expected: {
      result: { count: 2, wrapped: 0, complete: false, left: 0 },
      work: { outputCellsRead: 3, coldIndexCells: 6, sheetIndexBuilds: 1 },
    },
    run([pkg], call, rt) {
      const budget = { left: 3 };
      const r = call('storedCellsIn', rt.storedCellsIn)(partOf(pkg!, CELLS_PART), BOX, budget);
      return { ...r, left: budget.left };
    },
  },
  {
    // The second call of the same part and box is kept from the first: it visits nothing.
    check: 'reports.cells.stored-warm',
    ids: [STORED_CELLS],
    books: [cellsBook(BASE_ROWS)],
    expected: {
      result: [
        { count: 4, wrapped: 0, complete: true, left: 95 },
        { count: 4, wrapped: 0, complete: true, left: 100 },
      ],
      work: { outputCellsRead: 5, coldIndexCells: 6, sheetIndexBuilds: 1 },
    },
    run([pkg], call, rt) {
      const part = partOf(pkg!, CELLS_PART);
      return [0, 1].map(() => {
        const budget = { left: BUDGET };
        return { ...call('storedCellsIn', rt.storedCellsIn)(part, BOX, budget), left: budget.left };
      });
    },
  },
  {
    // `E3` holds its value inside `mc:AlternateContent`: a stored result that core cannot
    // resolve, so the box holds three results and one wrapped one.
    check: 'reports.cells.stored-wrapped',
    ids: [STORED_CELLS, INDEX_COUNTED],
    books: [cellsBook(WRAPPED_ROWS)],
    expected: {
      result: { count: 3, wrapped: 1, complete: true, left: 95 },
      work: { outputCellsRead: 5, coldIndexCells: 6, sheetIndexBuilds: 1 },
    },
    run([pkg], call, rt) {
      const budget = { left: BUDGET };
      const r = call('storedCellsIn', rt.storedCellsIn)(partOf(pkg!, CELLS_PART), BOX, budget);
      return { ...r, left: budget.left };
    },
  },
  {
    check: 'reports.cells.problems-clean',
    ids: [INDEX_PROBLEMS, INDEX_COUNTED],
    books: [cellsBook(BASE_ROWS)],
    expected: { result: false, work: { coldIndexCells: 6, sheetIndexBuilds: 1 } },
    run: ([pkg], call, rt) =>
      call('sheetIndexProblems', rt.sheetIndexProblems)(partOf(pkg!, CELLS_PART)),
  },
  {
    // Row 3 before row 2: the index leaves row 2 out, keeps three cells, and records a problem.
    check: 'reports.cells.problems-order',
    ids: [INDEX_PROBLEMS, INDEX_COUNTED],
    books: [cellsBook(ORDER_ROWS)],
    expected: { result: true, work: { coldIndexCells: 3, sheetIndexBuilds: 1 } },
    run: ([pkg], call, rt) =>
      call('sheetIndexProblems', rt.sheetIndexProblems)(partOf(pkg!, CELLS_PART)),
  },
  {
    // The shared formula range `E2:E3` meets the box: the walk of the six cells for the formula
    // ranges answers, and the cells inside the box are not walked. The bounds of the one range
    // meet the box, so its comparison costs one more unit of the budget.
    check: 'reports.cells.formula-ref',
    ids: [FORMULA_BY_RANGE, FORMULA_RANGES, INDEX_COUNTED],
    books: [cellsBook(SHARED_REF_ROWS)],
    expected: {
      result: { found: true, left: 93 },
      work: { comparedCells: 6, rangeComparisons: 1, coldIndexCells: 6, sheetIndexBuilds: 1 },
    },
    run([pkg], call, rt) {
      const budget = { left: BUDGET };
      const found = call('formulaIn', rt.formulaIn)(partOf(pkg!, CELLS_PART), BOX, budget);
      return { found, left: budget.left };
    },
  },
  {
    // `E2` holds a formula with no `@ref`: the six cells give no range, then the walk of the
    // five cells of rows 2 and 3 finds the formula.
    check: 'reports.cells.formula-cell',
    ids: [FORMULA_BY_CELL, FORMULA_BY_RANGE, FORMULA_RANGES, INDEX_COUNTED],
    books: [cellsBook(FORMULA_CELL_ROWS)],
    expected: {
      result: { found: true, left: 89 },
      work: { comparedCells: 11, coldIndexCells: 6, sheetIndexBuilds: 1 },
    },
    run([pkg], call, rt) {
      const budget = { left: BUDGET };
      const found = call('formulaIn', rt.formulaIn)(partOf(pkg!, CELLS_PART), BOX, budget);
      return { found, left: budget.left };
    },
  },
  {
    // The only formula is `G9`: seven cells give no range, and the five cells of rows 2 and 3
    // hold no formula.
    check: 'reports.cells.formula-away',
    ids: [FORMULA_BY_CELL, FORMULA_BY_RANGE, FORMULA_RANGES, INDEX_COUNTED],
    books: [cellsBook(FORMULA_AWAY_ROWS)],
    expected: {
      result: { found: false, left: 88 },
      work: { comparedCells: 12, coldIndexCells: 7, sheetIndexBuilds: 1 },
    },
    run([pkg], call, rt) {
      const budget = { left: BUDGET };
      const found = call('formulaIn', rt.formulaIn)(partOf(pkg!, CELLS_PART), BOX, budget);
      return { found, left: budget.left };
    },
  },
  {
    // Two reads of the same bytes: other part objects with the same content. Both walks visit
    // the five cells of rows 2 and 3, and the counts are equal.
    check: 'reports.cells.range-same',
    ids: [RANGE_BEFORE, RANGE_AFTER, INDEX_COUNTED],
    books: [cellsBook(BASE_ROWS), cellsBook(BASE_ROWS)],
    expected: {
      result: { changed: false, left: 90 },
      work: { comparedCells: 10, coldIndexCells: 12, sheetIndexBuilds: 2 },
    },
    run: ([a, b], call, rt) => rangeCase(a!, b!, call, rt),
  },
  {
    // `E3` is gone: the new revision walks four cells with no difference, and only the walk of
    // the old revision finds the cell that the new one lacks.
    check: 'reports.cells.range-removed',
    ids: [RANGE_BEFORE, RANGE_AFTER, INDEX_COUNTED],
    books: [cellsBook(BASE_ROWS), cellsBook(REMOVED_ROWS)],
    expected: {
      result: { changed: true, left: 91 },
      work: { comparedCells: 9, coldIndexCells: 11, sheetIndexBuilds: 2 },
    },
    run: ([a, b], call, rt) => rangeCase(a!, b!, call, rt),
  },
  {
    // `E3` is 21, not 20: the walk of the new revision finds it, so the old one is not walked.
    check: 'reports.cells.range-edited',
    ids: [RANGE_BEFORE, RANGE_AFTER, INDEX_COUNTED],
    books: [cellsBook(BASE_ROWS), cellsBook(EDITED_ROWS)],
    expected: {
      result: { changed: true, left: 95 },
      work: { comparedCells: 5, coldIndexCells: 12, sheetIndexBuilds: 2 },
    },
    run: ([a, b], call, rt) => rangeCase(a!, b!, call, rt),
  },
  {
    // The shared string indexes change and the items that they name do not.
    check: 'reports.cells.range-strings-same',
    ids: [RANGE_BEFORE, RANGE_AFTER],
    books: [stringsBook(), reorderedBook()],
    expected: { result: { changed: false, left: 90 }, work: { comparedCells: 10 } },
    run: ([a, b], call, rt) => rangeCase(a!, b!, call, rt),
  },
  {
    // The same index of `D3` names `West` before and `North` after.
    check: 'reports.cells.range-strings-renamed',
    ids: [RANGE_BEFORE, RANGE_AFTER],
    books: [stringsBook(), renamedBook()],
    expected: { result: { changed: true, left: 95 }, work: { comparedCells: 5 } },
    run: ([a, b], call, rt) => rangeCase(a!, b!, call, rt),
  },
];

function rangeCase(a: XlsxPackage, b: XlsxPackage, call: Call, rt: SourceRuntime) {
  const budget = { left: BUDGET };
  const changed = call('rangeChanged', rt.rangeChanged)(
    partOf(a, CELLS_PART),
    partOf(b, CELLS_PART),
    BOX,
    budget,
    tables(a, b)
  );
  return { changed, left: budget.left };
}

// ---------------------------------------------------------------- pivot-preview.ts

const SALES = (state: string, stale: readonly string[]) => [
  'Sales',
  'Report',
  state,
  stale,
  17,
  [],
  'A3:D7',
  5,
  SALES_CACHE,
];
const FILTERED = (state: string, stale: readonly string[]) => [
  'Filtered',
  'Report',
  state,
  stale,
  2,
  [],
  'F3:F4',
  5,
  SALES_CACHE,
];
const WORKED_CACHES = (invalid: boolean) => [[SALES_CACHE, [5], 2, ['stored', invalid]]];
const R1 = (state: string, stale: readonly string[]) => [
  'R1',
  'Report',
  state,
  stale,
  4,
  [],
  'D2:E3',
  1,
  REPORT_CACHE_PART,
];
const R1_CACHES = [[REPORT_CACHE_PART, [1], 1, ['not-saved', false]]];

/** Every preview case reads the package with `workbookIndex`: the site `PREVIEW_BOOK`. */
const OPENED_IDS = [PREVIEW_BOOK, PREVIEW_OPENED, BUILD_OPENED, FACTS_OPENED];
const STRING_IDS = [
  ...OPENED_IDS,
  PREVIEW_STRINGS,
  BUILD_STRINGS,
  FACTS_STRINGS_OPENED,
  FACTS_STRINGS_CURRENT,
];

const PREVIEW_CASES: readonly Case[] = [
  {
    // The worked case: 17 stored cells of `Sales` in `A3:D7` and 2 of `Filtered` in `F3:F4`.
    // The walks visit the 19 cells of rows 3 to 7 and the 8 cells of rows 3 and 4 of sheet
    // `Report`. With no opened package, only the full calculation request is read: no
    // `x:calcPr/@fullCalcOnLoad` on the workbook, and two sheets with no `x:sheetCalcPr`.
    check: 'reports.preview.worked',
    ids: [PREVIEW_BOOK],
    books: [WORKED],
    expected: {
      result: {
        tables: [SALES('unverified', []), FILTERED('unverified', [])],
        caches: WORKED_CACHES(false),
        problems: [],
      },
      work: {
        previews: 1,
        tablePartsRead: 2,
        cachePartsRead: 1,
        outputCellsRead: 27,
        sheetPartsChecked: 2,
        comparedCells: 0,
        overlapPairs: 1,
        recordsPartsRead: 0,
        // The cold indexes: 21 cells of `Report`, and 12 of the source sheet `Data`.
        coldIndexCells: 33,
      },
    },
    run: ([pkg], call, rt) =>
      previewFacts(
        call('previewWithBudget', rt.previewWithBudget)(pkg!, undefined, PREVIEW_BUDGET)
      ),
  },
  {
    // No workbook part: no index, so the preview is empty and builds nothing.
    check: 'reports.preview.no-workbook',
    ids: [PREVIEW_BOOK],
    books: [WORKED],
    expected: {
      result: { tables: [], caches: [], problems: [] },
      work: { previews: 0, tablePartsRead: 0 },
    },
    run: ([pkg], call, rt) =>
      previewFacts(
        call('previewWithBudget', rt.previewWithBudget)(
          withoutWorkbook(pkg!),
          undefined,
          PREVIEW_BUDGET
        )
      ),
  },
  {
    // A second read of the same package and options returns the kept result.
    check: 'reports.preview.warm',
    ids: [PREVIEW_BOOK],
    books: [WORKED],
    expected: { result: [true, 2], work: { previews: 1, tablePartsRead: 2 } },
    run([pkg], call, rt) {
      const preview = call('previewWithBudget', rt.previewWithBudget);
      const first = preview(pkg!, undefined, PREVIEW_BUDGET);
      const second = preview(pkg!, undefined, PREVIEW_BUDGET);
      return [first === second, second.tables.length];
    },
  },
  {
    // `@invalid="1"` on the shared cache marks both reports stale.
    check: 'reports.preview.invalid-cache',
    ids: [PREVIEW_BOOK],
    books: [PIVOT_REPORT_CASES['invalid-cache']],
    expected: {
      result: {
        tables: [SALES('stale', ['cache-invalid']), FILTERED('stale', ['cache-invalid'])],
        caches: WORKED_CACHES(true),
        problems: [],
      },
      work: { previews: 1 },
    },
    run: ([pkg], call, rt) =>
      previewFacts(
        call('previewWithBudget', rt.previewWithBudget)(pkg!, undefined, PREVIEW_BUDGET)
      ),
  },
  {
    // A full calculation on load, and `Data!B2` holds a formula inside the source `A1:B3`: the
    // six source cells give no range, and the walk of rows 1 to 3 finds the formula. The
    // workbook request answers before any sheet is visited.
    check: 'reports.preview.full-calc',
    ids: [PREVIEW_BOOK],
    books: [reportBook({ formula: true, fullCalc: true })],
    expected: {
      result: { tables: [R1('stale', ['source-formula'])], caches: R1_CACHES, problems: [] },
      work: {
        previews: 1,
        comparedCells: 12,
        sheetPartsChecked: 0,
        outputCellsRead: 5,
        coldIndexCells: 11,
      },
    },
    run: ([pkg], call, rt) =>
      previewFacts(
        call('previewWithBudget', rt.previewWithBudget)(pkg!, undefined, PREVIEW_BUDGET)
      ),
  },
  {
    // The same request with no formula in the source: the six source cells hold none.
    check: 'reports.preview.full-calc-plain',
    ids: [PREVIEW_BOOK],
    books: [reportBook({ fullCalc: true })],
    expected: {
      result: { tables: [R1('unverified', [])], caches: R1_CACHES, problems: [] },
      work: {
        previews: 1,
        comparedCells: 6,
        sheetPartsChecked: 0,
        outputCellsRead: 5,
        coldIndexCells: 11,
      },
    },
    run: ([pkg], call, rt) =>
      previewFacts(
        call('previewWithBudget', rt.previewWithBudget)(pkg!, undefined, PREVIEW_BUDGET)
      ),
  },
  {
    // A session edit of the source cell `Data!C2` (East/A, 10 to 25) marks both reports that
    // share the cache stale. The walk of the new source revision visits its 12 cells and finds
    // the change; the report sheet is the same part, so its output is not compared.
    check: 'reports.preview.session-source',
    ids: OPENED_IDS,
    books: [WORKED],
    expected: {
      result: {
        tables: [SALES('stale', ['source-edited']), FILTERED('stale', ['source-edited'])],
        caches: WORKED_CACHES(false),
        problems: [],
      },
      work: { previews: 1, comparedCells: 12, sheetPartsChecked: 0, outputCellsRead: 27 },
    },
    run: ([pkg], call, rt) => sessionPreview(pkg!, [num('Data', 'C2', 25)], call, rt),
  },
  {
    // A session edit of the stored output cell `Report!B5` marks `Sales` stale, and `Filtered`
    // stays unverified. The source sheet is the same part, so only the formula check walks its
    // 12 cells. `Sales` finds the change in the 19 cells of rows 3 to 7; `Filtered` walks the
    // 8 cells of rows 3 and 4 in both revisions. Both sheets are visited for the session facts.
    check: 'reports.preview.session-output',
    ids: OPENED_IDS,
    books: [WORKED],
    expected: {
      result: {
        tables: [SALES('stale', ['output-edited']), FILTERED('unverified', [])],
        caches: WORKED_CACHES(false),
        problems: [],
      },
      work: { previews: 1, comparedCells: 47, sheetPartsChecked: 2, outputCellsRead: 27 },
    },
    run: ([pkg], call, rt) => sessionPreview(pkg!, [num('Report', 'B5', 11)], call, rt),
  },
  {
    // A session edit outside the source and the output (`Data!E9`) changes nothing. Both walks
    // of the source visit 12 cells, and the formula check walks 12 more. The opened index
    // resolves the old revision of each sheet; without it, both reports would be stale.
    check: 'reports.preview.session-outside',
    ids: OPENED_IDS,
    books: [WORKED],
    expected: {
      result: {
        tables: [SALES('unverified', []), FILTERED('unverified', [])],
        caches: WORKED_CACHES(false),
        problems: [],
      },
      work: { previews: 1, comparedCells: 36, sheetPartsChecked: 1, outputCellsRead: 27 },
    },
    run: ([pkg], call, rt) => sessionPreview(pkg!, [num('Data', 'E9', 1)], call, rt),
  },
  {
    // A reopened copy whose shared string table is in another order, with the indexes of `D2`
    // and `D3` changed to match: the shown labels are the same, so the output is unverified,
    // not stale. Every part is another object, so the source is walked twice (12), checked for
    // a formula (6), and the output is walked in both revisions (10).
    check: 'reports.preview.reopened-strings',
    ids: STRING_IDS,
    books: [reportBook(), reportBook({ strings: 'reordered' })],
    expected: {
      result: { tables: [R1('unverified', [])], caches: R1_CACHES, problems: [] },
      // The cold indexes: 5 cells of `Report` and 6 of `Data`, in each of the two packages.
      work: {
        previews: 1,
        comparedCells: 28,
        sheetPartsChecked: 0,
        outputCellsRead: 5,
        coldIndexCells: 22,
      },
    },
    run: ([opened, pkg], call, rt) =>
      previewFacts(call('previewWithBudget', rt.previewWithBudget)(pkg!, opened!, PREVIEW_BUDGET)),
  },
  {
    // A reopened copy whose second string item is `North`, not `West`: the label of `D3`
    // changed, so the output is stale. The walk of the new output stops comparing at `D3`, and
    // the old output is not walked (18 + 5).
    check: 'reports.preview.reopened-renamed',
    ids: STRING_IDS,
    books: [reportBook(), reportBook({ strings: 'renamed' })],
    expected: {
      result: { tables: [R1('stale', ['output-edited'])], caches: R1_CACHES, problems: [] },
      work: {
        previews: 1,
        comparedCells: 23,
        sheetPartsChecked: 0,
        outputCellsRead: 5,
        coldIndexCells: 22,
      },
    },
    run: ([opened, pkg], call, rt) =>
      previewFacts(call('previewWithBudget', rt.previewWithBudget)(pkg!, opened!, PREVIEW_BUDGET)),
  },
  {
    // `Data` is named `DataA`, and `Report` is named `Data_x0041_` in the file, which decodes to
    // `DataA` too (`ST_Xstring`, 22.9.2.19). The owner sheet of both reports is not certain
    // (`ambiguous-sheet`), so core reads no output range: both are `unavailable`, with no
    // stored cell read. Output ownership is `ambiguous` under either name.
    check: 'reports.preview.decoded-collision',
    ids: [PREVIEW_BOOK],
    books: [() => decodedNamesWorked('Data_x0041_')],
    expected: {
      result: {
        tables: [
          [
            'Sales',
            'Data_x0041_',
            'unavailable',
            [],
            0,
            ['ambiguous-sheet'],
            'A3:D7',
            5,
            SALES_CACHE,
          ],
          [
            'Filtered',
            'Data_x0041_',
            'unavailable',
            [],
            0,
            ['ambiguous-sheet'],
            'F3:F4',
            5,
            SALES_CACHE,
          ],
        ],
        caches: WORKED_CACHES(false),
        problems: [],
        owners: ['ambiguous', 'ambiguous'],
      },
      work: { previews: 1, outputCellsRead: 0 },
    },
    run: ([pkg], call, rt) =>
      ownedFacts(call('previewWithBudget', rt.previewWithBudget)(pkg!, undefined, PREVIEW_BUDGET), [
        'Data_x0041_',
        'DataA',
      ]),
  },
  {
    // The control: `Report` is named `Data_x005F_x0041_`, which decodes to `Data_x0041_`, a name
    // that no other sheet has. Both reports keep their owner and stored cells (19 + 8 read),
    // and the cell `A3` belongs to `Sales` on that sheet only.
    check: 'reports.preview.decoded-distinct',
    ids: [PREVIEW_BOOK],
    books: [() => decodedNamesWorked('Data_x005F_x0041_')],
    expected: {
      result: {
        tables: [
          ['Sales', 'Data_x005F_x0041_', 'unverified', [], 17, [], 'A3:D7', 5, SALES_CACHE],
          ['Filtered', 'Data_x005F_x0041_', 'unverified', [], 2, [], 'F3:F4', 5, SALES_CACHE],
        ],
        caches: WORKED_CACHES(false),
        problems: [],
        owners: ['Sales', null],
      },
      work: { previews: 1, outputCellsRead: 27 },
    },
    run: ([pkg], call, rt) =>
      ownedFacts(call('previewWithBudget', rt.previewWithBudget)(pkg!, undefined, PREVIEW_BUDGET), [
        'Data_x005F_x0041_',
        'DataA',
      ]),
  },
  {
    // A session revision that shares every part with the opened package except the shared
    // string table, whose item 1 is `North`: `D3` keeps index 1, so its label changed. The table
    // differs before any sheet is checked. The source (same part, other tables) is walked twice
    // and checked for a formula (18); the walk of the new output stops comparing at `D3` (5).
    // The sheet parts are shared, so each cold index is built once: 6 cells and 5 cells.
    check: 'reports.preview.session-strings',
    ids: STRING_IDS,
    books: [reportBook(), reportBook({ strings: 'renamed' })],
    expected: {
      result: { tables: [R1('stale', ['output-edited'])], caches: R1_CACHES, problems: [] },
      work: {
        previews: 1,
        comparedCells: 23,
        sheetPartsChecked: 0,
        outputCellsRead: 5,
        coldIndexCells: 11,
      },
    },
    run: ([opened, renamed], call, rt) =>
      previewFacts(
        call('previewWithBudget', rt.previewWithBudget)(
          withStringsOf(opened!, renamed!),
          opened!,
          PREVIEW_BUDGET
        )
      ),
  },
  {
    // The control: a table of the same content from a second read. The table is another
    // object, so the cells are compared: the source twice and for a formula (18), and the
    // output in both revisions (10). No label changed, so the report stays unverified.
    check: 'reports.preview.session-strings-same',
    ids: STRING_IDS,
    books: [reportBook(), reportBook()],
    expected: {
      result: { tables: [R1('unverified', [])], caches: R1_CACHES, problems: [] },
      work: {
        previews: 1,
        comparedCells: 28,
        sheetPartsChecked: 0,
        outputCellsRead: 5,
        coldIndexCells: 11,
      },
    },
    run: ([opened, again], call, rt) =>
      previewFacts(
        call('previewWithBudget', rt.previewWithBudget)(
          withStringsOf(opened!, again!),
          opened!,
          PREVIEW_BUDGET
        )
      ),
  },
];

// ---------------------------------------------------------------- pivot-records.ts

const s = (value: string) => ({ kind: 'string', value });
const n = (value: number) => ({ kind: 'number', value });

const RECORD_CASES: readonly Case[] = [
  {
    // The worked records: region and product as shared item indexes, the amount as a number.
    check: 'reports.records.worked',
    ids: [CACHE_RECORDS],
    books: [WORKED],
    expected: {
      result: {
        ok: true,
        records: [
          [s('East'), s('A'), n(10)],
          [s('East'), s('B'), n(30)],
          [s('West'), s('A'), n(20)],
        ],
      },
      work: { recordsPartsRead: 1, recordsRead: 3, previews: 0 },
    },
    run: ([pkg], call, rt) =>
      call('readPivotCacheRecords', rt.readPivotCacheRecords)(pkg!, SALES_CACHE),
  },
  {
    // The first record names shared item 7 of the product field, which has two.
    check: 'reports.records.bad-index',
    ids: [CACHE_RECORDS],
    books: [PIVOT_REPORT_CASES['bad-records']],
    expected: {
      result: { ok: false, reason: 'shared-index', record: 0, field: 1 },
      work: { recordsPartsRead: 1, recordsRead: 1 },
    },
    run: ([pkg], call, rt) =>
      call('readPivotCacheRecords', rt.readPivotCacheRecords)(pkg!, SALES_CACHE),
  },
  {
    // No workbook part: no index, so no cache definition part, and no records part is read.
    check: 'reports.records.no-workbook',
    ids: [CACHE_RECORDS],
    books: [WORKED],
    expected: { result: { ok: false, reason: 'no-cache' }, work: { recordsPartsRead: 0 } },
    run: ([pkg], call, rt) =>
      call('readPivotCacheRecords', rt.readPivotCacheRecords)(withoutWorkbook(pkg!), SALES_CACHE),
  },
  {
    // Two records at most: the element budget is 2 * (3 + 1) + 2 = 10, and the part holds 13
    // elements (the root, three `x:r`, nine values), so the read refuses it before any record.
    check: 'reports.records.limit',
    ids: [CACHE_RECORDS],
    books: [WORKED],
    expected: {
      result: { ok: false, reason: 'past-limit' },
      work: { recordsPartsRead: 1, recordsRead: 0 },
    },
    run: ([pkg], call, rt) =>
      call('readPivotCacheRecords', rt.readPivotCacheRecords)(pkg!, SALES_CACHE, {
        maxRecords: 2,
        maxBytes: 1024 * 1024,
      }),
  },
];

/** Every case of the source run. */
export const SOURCE_CASES: readonly Case[] = [...CELL_CASES, ...PREVIEW_CASES, ...RECORD_CASES];
