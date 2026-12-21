// The checks of the sheet index reads that the table ops reach through two helpers (change
// `workbook-table-editing`, task 2.1; work check `table.filter` of
// `openspec/changes/workbook-pro-modules/work-checks.md`):
//
// - `listBlocker` (`table-edit/apply.ts`) reads the cell index of the worksheet of the op, after
//   the table list check, and refuses a sheet whose index has a problem (`invalid-sheet`). Each
//   table op reaches it: a create through `createTable`, every other op straight from `applyOne`,
//   and both through `applyTableOp`.
// - `headerCellsChanged` (`table-edit/header-guard.ts`) asks whether an edit changed the value of
//   a header cell of a table: first whether the header row changed (`rowsChanged`), then the cell
//   (`x:c`, `CT_Cell`, ECMA-376 Part 1, 18.3.1.4) of each column in both revisions. The table guard
//   calls it for a table whose `x:tableColumns` (`CT_TableColumns`, 18.5.1.4) holds Markup
//   Compatibility content, and `wrappedRejection` calls it for each table of a worksheet whose
//   `x:tableParts` (`CT_TableParts`, 18.3.1.95) is inside `mc:AlternateContent` (ECMA-376 Part 3,
//   7.5). The column names cannot be compared there, so a changed header cell is refused
//   (`table-unverified`), and an edit of records or of the cell format passes.
// - The table guard asks `rowsChanged` directly for a sheet whose tables are plain.
//
// Each check seeds the content that its site must find at one destination, and pairs it with a
// case where the content is absent or at another destination: another worksheet for the index
// problem, a cell outside the table range in the header row for the header edit. So a site that
// is not reached, or that reads the wrong part or the wrong cells, changes the outcome.
//
// The generated workbooks: the worksheet `S` with the table `Years` over `A1:B3`
// (`x:table`, `CT_Table`, 18.5.1.2; its part named by `x:tablePart`, `CT_TablePart`, 18.3.1.94),
// whose header cells are numbers with a General cell format, and the worksheet `T`. A cell index
// problem is a duplicate cell reference in one `x:row` (`CT_Row`, 18.3.1.73).

import { c, row, type FixtureWorkbook } from '../../../fixtures/builder.ts';
import type { XlsxPackage } from '../../../../packages/core/src/store/package/package.ts';
import { WorkbookDocumentStore } from '../../../../packages/core/src/store/store/document-store.ts';
import {
  applyOps,
  type ApplyResult,
  type OpRejection,
  type WorkbookOp,
} from '../../../../packages/core/src/store/store/ops.ts';
import { tableGuardRejection } from '../../../../packages/core/src/store/table-edit/header-guard.ts';
import { sheetTables } from '../../../../packages/core/src/store/workbook/table-index.ts';
import {
  sheetByName,
  workbookIndex,
} from '../../../../packages/core/src/store/workbook/workbook-index.ts';
import type { Call, Mark, OwnerCase } from './cases.ts';
import {
  CELLS_NEW,
  CELLS_OLD,
  CELLS_ROWS,
  GUARD_AMBIGUOUS,
  GUARD_ROWS,
  GUARD_SITE,
  LIST_BLOCKER,
  LIST_CREATE,
  LIST_ONE,
  LIST_ONE_CREATE,
  LIST_TABLE_OP,
  OWNER,
  WRAPPED,
} from './sites.ts';

// ---------------------------------------------------------------- generated workbooks

const X = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const TABLE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/table';
const TABLE_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml';
const GENERAL_XF = '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>';
const PARTS = '<tableParts count="1"><tablePart r:id="rIdT1"/></tableParts>';
/** A `mc:Choice` (Part 3, 7.6) whose `@Requires` names the SpreadsheetML prefix. */
const choice = (content: string) =>
  `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice Requires="x" xmlns:x="${X}">${content}</mc:Choice></mc:AlternateContent>`;

/** How the worksheet `S` lists its table, and how the table lists its columns. */
export type Layout = 'plain' | 'ambiguous-columns' | 'wrapped-list';

/** A duplicate cell reference: a problem of the cell index of the sheet that holds it. */
const DUPLICATE = row(9, [c('A9', 1), c('A9', 2)]);

/**
 * The workbook of the site checks. `problem` puts a duplicate cell on `S` or on `T`, or nowhere.
 */
export function siteBook(
  layout: Layout = 'plain',
  problem: 'none' | 'S' | 'T' = 'none'
): FixtureWorkbook {
  const extraColumn =
    layout === 'ambiguous-columns' ? choice('<tableColumn id="3" name="2026"/>') : '';
  const table =
    `<table xmlns="${X}" id="1" name="Years" displayName="Years" ref="A1:B3">` +
    `<tableColumns count="2"><tableColumn id="1" name="2024"/><tableColumn id="2" name="2025"/>${extraColumn}</tableColumns></table>`;
  return {
    sheets: [
      {
        name: 'S',
        rows:
          row(1, [c('A1', 2024, { s: 1 }), c('B1', 2025, { s: 1 })]) +
          row(2, [c('A2', 1), c('B2', 2)]) +
          row(3, [c('A3', 3), c('B3', 4)]) +
          row(5, [c('D5', 'Code'), c('E5', 'Rate')]) +
          row(6, [c('D6', 'a'), c('E6', 1)]) +
          (problem === 'S' ? DUPLICATE : ''),
        afterPageSetup: layout === 'wrapped-list' ? choice(PARTS) : PARTS,
        rels: [['rIdT1', TABLE_REL, '../tables/table1.xml']],
      },
      { name: 'T', rows: row(1, [c('A1', 1)]) + (problem === 'T' ? DUPLICATE : '') },
    ],
    styles: { cellXfs: [GENERAL_XF, GENERAL_XF] },
    extraParts: [['xl/tables/table1.xml', TABLE_TYPE, new TextEncoder().encode(table)]],
  };
}

// ---------------------------------------------------------------- results

const partOf = (pkg: XlsxPackage, sheet: string) =>
  sheetByName(workbookIndex(pkg)!, sheet)!.partName!;

/**
 * Why a refusal names a header cell: the guard's detail of a changed header cell of a table whose
 * columns cannot be compared, `table-header` of the header check, or another reason.
 */
function reasonOf(r: OpRejection): string {
  if (r.code === 'table-unverified')
    return r.detail?.endsWith('the edit changes a header cell of Years') ? 'header-cell' : 'other';
  return r.code === 'table-header' ? 'column-name' : 'other';
}

/** The refusal of an op or a transaction, without its path: its code, subject and reason. */
const refusalOf = (r: OpRejection) => ({
  refused: r.code,
  subject: r.subject?.startsWith('/') ? 'part' : (r.subject ?? null),
  reason: reasonOf(r),
});

/** The result of `applyOps` on `S`: the refusal, or the tables of `S` and the inverse ops. */
function opResult(r: ApplyResult) {
  if (!r.ok) return refusalOf(r.rejection);
  return {
    tables: sheetTables(r.pkg, partOf(r.pkg, 'S')).tables.map((t) => [t.displayName, t.range]),
    inverse: r.inverse.map((o) => o.op),
  };
}

export const siteOps = (pkg: XlsxPackage, call: Call, list: readonly WorkbookOp[]) =>
  opResult(call('applyOps', applyOps)(pkg, list));

/** One transaction on a new store over `pkg`: committed, or its refusal. */
export function siteTransact(pkg: XlsxPackage, call: Call, list: readonly WorkbookOp[]) {
  const store = new WorkbookDocumentStore(pkg);
  const r = call('transact', (o: readonly WorkbookOp[]) => store.transact(o))(list);
  return r.ok ? { committed: r.revision } : refusalOf(r.rejection);
}

/**
 * The table guard called directly from `pkg` to the result of `list`, with the changed parts of
 * the sheets `changed`. A case names another sheet than the one that changed to seed a guard
 * that is told the wrong destination.
 */
export function siteGuard(
  pkg: XlsxPackage,
  call: Call,
  mark: Mark,
  list: readonly WorkbookOp[],
  changed: readonly string[]
) {
  const after = applyOps(pkg, list);
  if (!after.ok) throw new Error('the edit of a guard case is refused');
  // Each part that the edit wrote gets its origin for the input digest: the part and the edit.
  for (const [name, part] of after.pkg.parts)
    if (pkg.parts.get(name) !== part) mark(part, `book0:${name}+edit`);
  const r = call('tableGuardRejection', tableGuardRejection)(
    pkg,
    after.pkg,
    changed.map((s) => partOf(pkg, s))
  );
  return r ? refusalOf(r) : null;
}

// ---------------------------------------------------------------- ops

const RENAME: WorkbookOp = { op: 'renameTable', sheet: 'S', table: 'Years', name: 'Spans' };
const CREATE: WorkbookOp = {
  op: 'createTable',
  sheet: 'S',
  ref: 'D5:E6',
  name: 'Codes',
  hasHeaders: true,
};
const value = (ref: string, n: number): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'S',
  ref,
  value: { type: 'number', value: n },
});
/** Another General cell format for `A1`: the row element changes, the cell value does not. */
const FORMAT_A1: WorkbookOp = { op: 'setCellFormatIndex', sheet: 'S', ref: 'A1', index: 2 };

/** The edits of the header guard cases, by the cell they change. */
export const EDITS = {
  /** A new value of the header cell `A1`. */
  header: value('A1', 2030),
  /** A new cell format of the header cell `A1` only. */
  format: FORMAT_A1,
  /** A new value of the record cell `A2`. */
  record: value('A2', 9),
  /** A new cell `C1` in the header row, outside the table range. */
  outside: value('C1', 9),
} as const;
export type EditKind = keyof typeof EDITS;

const LIST_OTHER = [LIST_BLOCKER, LIST_ONE, LIST_TABLE_OP];
const LIST_NEW = [LIST_BLOCKER, LIST_ONE_CREATE, LIST_CREATE, LIST_TABLE_OP];
const RENAMED = { tables: [['Spans', [0, 0, 2, 1]]], inverse: ['restoreParts'] };
const CREATED = {
  tables: [
    ['Years', [0, 0, 2, 1]],
    ['Codes', [4, 3, 5, 4]],
  ],
  inverse: ['restoreParts'],
};
const INVALID_S = { refused: 'invalid-sheet', subject: 'S', reason: 'other' };
const HEADER_CELL = { refused: 'table-unverified', subject: 'part', reason: 'header-cell' };

/** A case on `siteBook(layout, problem)` that runs one op through `applyOps`. */
function opCase(
  name: string,
  ids: readonly string[],
  problem: 'none' | 'S' | 'T',
  op: WorkbookOp,
  expected: OwnerCase['expected']
): OwnerCase {
  return {
    check: `${OWNER}.${name}`,
    ids,
    books: [siteBook('plain', problem)],
    expected,
    run: ([pkg], call) => siteOps(pkg!, call, [op]),
  };
}

/** A case that runs one edit through `WorkbookDocumentStore.transact`. */
export function editCase(
  name: string,
  ids: readonly string[],
  layout: Layout,
  edit: EditKind,
  expected: OwnerCase['expected']
): OwnerCase {
  return {
    check: `${OWNER}.${name}`,
    ids,
    books: [siteBook(layout)],
    expected,
    run: ([pkg], call) => siteTransact(pkg!, call, [EDITS[edit]]),
  };
}

/** A case that calls the table guard directly, told that the sheets `changed` changed. */
export function guardCase(
  name: string,
  ids: readonly string[],
  layout: Layout,
  edit: EditKind,
  changed: readonly string[],
  expected: OwnerCase['expected']
): OwnerCase {
  return {
    check: `${OWNER}.${name}`,
    ids,
    books: [siteBook(layout)],
    expected,
    run: ([pkg], call, mark) => siteGuard(pkg!, call, mark, [EDITS[edit]], changed),
  };
}

/** The sites of a header cell check that reads both cell maps. */
const CELLS = [CELLS_ROWS, CELLS_OLD, CELLS_NEW];

// The pinned work of each case is counted by hand, from the source of each site:
// - `tableOps`: `applyTableOp` counts each op once, applied or refused.
// - `guardSheets`: one worksheet with tables changed. `guardTables`: its one table. `guardWrapped`:
//   the sheet whose list is inside `mc:AlternateContent`.
// - `headerTablesChecked` and `headerCellsCompared` (`validate-headers.ts`): the full header
//   check runs only for a sheet whose header row changed and whose tables are plain or
//   ambiguous; the wrapped path refuses or passes without it.
export const SITE_CASES: readonly OwnerCase[] = [
  // ---------------------------------------------------------------- listBlocker
  opCase('list.rename-clean', LIST_OTHER, 'none', RENAME, {
    result: RENAMED,
    work: { appliedOps: 1, refusedOps: 0 },
  }),
  // The index of `S` places two cells at A9: the op is refused before it builds any part.
  opCase('list.rename-problem', LIST_OTHER, 'S', RENAME, {
    result: INVALID_S,
    work: { appliedOps: 0, refusedOps: 1, referenceFormulas: 0 },
  }),
  // The problem is on `T`: the index of `S`, which the op reads, has none.
  opCase('list.rename-problem-elsewhere', LIST_OTHER, 'T', RENAME, {
    result: RENAMED,
    work: { appliedOps: 1, refusedOps: 0 },
  }),
  opCase('list.create-clean', LIST_NEW, 'none', CREATE, {
    result: CREATED,
    work: { appliedOps: 1, refusedOps: 0, headerCellsRead: 2, rangeTablesCompared: 1 },
  }),
  // Refused before the name, range and header checks: none of them runs.
  opCase('list.create-problem', LIST_NEW, 'S', CREATE, {
    result: INVALID_S,
    work: { appliedOps: 0, refusedOps: 1, headerCellsRead: 0, rangeTablesCompared: 0 },
  }),
  opCase('list.create-problem-elsewhere', LIST_NEW, 'T', CREATE, {
    result: CREATED,
    work: { appliedOps: 1, refusedOps: 0, headerCellsRead: 2, rangeTablesCompared: 1 },
  }),
  // ---------------------------------------------------------------- tables whose columns are ambiguous
  // The guard asks `headerCellsChanged` for `Years`; the changed header value is refused before
  // the full header check.
  editCase('guard.columns-header', [GUARD_AMBIGUOUS, ...CELLS], 'ambiguous-columns', 'header', {
    result: HEADER_CELL,
    work: { guardSheets: 1, guardTables: 1, guardWrapped: 0, headerTablesChecked: 0 },
  }),
  // The header row changed, its values did not: the full check compares the one changed cell.
  editCase('guard.columns-format', [GUARD_AMBIGUOUS, ...CELLS], 'ambiguous-columns', 'format', {
    result: { committed: 1 },
    work: { guardSheets: 1, guardTables: 1, headerTablesChecked: 1, headerCellsCompared: 1 },
  }),
  // `C1` is in the header row but outside `A1:B3`: both cells of the table keep their values.
  editCase('guard.columns-outside', [GUARD_AMBIGUOUS, ...CELLS], 'ambiguous-columns', 'outside', {
    result: { committed: 1 },
    work: { guardSheets: 1, guardTables: 1, headerTablesChecked: 1, headerCellsCompared: 0 },
  }),
  // A record edit: the header row did not change, so no cell is read and no check runs.
  editCase('guard.columns-record', [GUARD_AMBIGUOUS, CELLS_ROWS], 'ambiguous-columns', 'record', {
    result: { committed: 1 },
    work: { guardSheets: 1, guardTables: 1, headerTablesChecked: 0, headerCellsCompared: 0 },
  }),
  // ---------------------------------------------------------------- a table list inside mc:AlternateContent
  editCase('guard.wrapped-header', [GUARD_SITE, WRAPPED, ...CELLS], 'wrapped-list', 'header', {
    result: HEADER_CELL,
    work: { guardSheets: 1, guardTables: 1, guardWrapped: 1, headerTablesChecked: 0 },
  }),
  editCase('guard.wrapped-format', [GUARD_SITE, WRAPPED, ...CELLS], 'wrapped-list', 'format', {
    result: { committed: 1 },
    work: { guardSheets: 1, guardTables: 1, guardWrapped: 1, headerTablesChecked: 0 },
  }),
  editCase('guard.wrapped-outside', [GUARD_SITE, WRAPPED, ...CELLS], 'wrapped-list', 'outside', {
    result: { committed: 1 },
    work: { guardSheets: 1, guardTables: 1, guardWrapped: 1, headerTablesChecked: 0 },
  }),
  editCase('guard.wrapped-record', [GUARD_SITE, WRAPPED, CELLS_ROWS], 'wrapped-list', 'record', {
    result: { committed: 1 },
    work: { guardSheets: 1, guardTables: 1, guardWrapped: 1, headerTablesChecked: 0 },
  }),
  // The guard called directly with the changed sheet and `T`, which has no table list: `T` costs
  // one skip, and `S` is refused as in the transaction.
  guardCase(
    'guard.wrapped-direct',
    [GUARD_SITE, WRAPPED, ...CELLS],
    'wrapped-list',
    'header',
    ['T', 'S'],
    {
      result: HEADER_CELL,
      work: { guardSheets: 1, guardTables: 1, guardWrapped: 1, guardSkips: 1 },
    }
  ),
  // ---------------------------------------------------------------- plain tables
  // The plain path asks `rowsChanged` directly: a changed header row goes to the full check.
  editCase('guard.plain-header', [GUARD_ROWS], 'plain', 'header', {
    result: { refused: 'table-header', subject: 'S!A1', reason: 'column-name' },
    work: { guardSheets: 1, guardTables: 1, guardWrapped: 0, headerTablesChecked: 1 },
  }),
  editCase('guard.plain-record', [GUARD_ROWS], 'plain', 'record', {
    result: { committed: 1 },
    work: { guardSheets: 1, guardTables: 1, headerTablesChecked: 0, headerCellsCompared: 0 },
  }),
];
