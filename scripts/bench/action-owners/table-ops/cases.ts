// The executed checks of the table ops (change `workbook-table-editing`, task 2.1; work check
// `table.filter` of `openspec/changes/workbook-pro-modules/work-checks.md`): each new op through
// `applyOps`, applied and refused; the table guard of a transaction through
// `WorkbookDocumentStore.transact`, and called with two revisions that share no row record; and
// the protection refusal of a table op, a sheet list op, a value edit and a format edit. Each
// case runs checked production functions on generated workbooks, and fixes its result and its
// work before the run. Each site has two cases with different outcomes. The cases read no file
// and no private data.
//
// The generated workbooks, by ECMA-376 Part 1:
// - The catalog fixture `table-preview` (`scripts/fixtures/table-cases.ts`): the table `Items`
//   (`x:table`, `CT_Table`, 18.5.1.2) with a totals row and stored formulas that name it, the
//   table `Rates` with no formula that names it, and a sheet filter on `Log` (18.3.1.2).
// - A sheet whose header row holds a shared string (18.4.9), a number with a cell format of
//   General (`x:c/@s`, 18.3.1.4, `numFmtId` 0), and another shared string.
// - Sheet protection (`x:sheetProtection`, `CT_SheetProtection`, 18.3.1.85) and workbook
//   protection (`x:workbookProtection/@lockStructure`, `CT_WorkbookProtection`, 18.2.29), with a
//   cell format whose `x:protection/@locked` is 0 (`CT_CellProtection`, 18.8.33).

import { c, row, type FixtureWorkbook } from '../../../fixtures/builder.ts';
import { tablePreviewWorkbook } from '../../../fixtures/table-cases.ts';
import type {
  XlsxPackage,
  PackagePart,
} from '../../../../packages/core/src/store/package/package.ts';
import { withPart } from '../../../../packages/core/src/store/store/cells.ts';
import {
  applyOps,
  type ApplyResult,
  type WorkbookOp,
} from '../../../../packages/core/src/store/store/ops.ts';
import { WorkbookDocumentStore } from '../../../../packages/core/src/store/store/document-store.ts';
import { tableGuardRejection } from '../../../../packages/core/src/store/table-edit/header-guard.ts';
import { sheetTables } from '../../../../packages/core/src/store/workbook/table-index.ts';
import {
  sheetByName,
  workbookIndex,
} from '../../../../packages/core/src/store/workbook/workbook-index.ts';
import {
  APPLY_ONE,
  APPLY_TABLE_OP,
  CREATE,
  EDIT_BOOK,
  EDIT_NEW,
  EDIT_OLD,
  EDIT_STYLES,
  EMPTY_ROWS,
  GUARD_ROWS,
  HEADER_SHEET,
  LABEL,
  LOCK_BOOK,
  LOCK_FORMAT,
  LOCK_SHEET,
  LOCK_VALUE,
  NAME,
  NAMES_BOOK,
  NAMES_SHEET,
  NAMES_STYLES,
  OWNER,
  RANGE_SHEET,
  RANGE_SITE,
  REFS_BOOK,
  REFS_SHEET,
  RESOLVE,
  ROWS_NEW,
  ROWS_OLD,
  STAGE,
  TEXT_FORMAT,
  TEXT_STRINGS,
  TEXT_STYLES,
} from './sites.ts';
import { SITE_CASES } from './site-cases.ts';
import { FORMAT_CASES } from './format-cases.ts';
import { SORT_CASES } from './sort-cases.ts';
import { FILTER_CASES } from './filter-cases.ts';
import { LIST_FILTER_CASES } from './worksheet-filter-cases.ts';
import { LIST_SORT_CASES } from './worksheet-sort-cases.ts';

export type Call = <A extends unknown[], R>(
  name: string,
  fn: (...args: A) => R
) => (...args: A) => R;

/** Gives a composed object the origin `label` for the input digest, and returns it. */
export type Mark = <T extends object>(value: T, label: string) => T;

/** One check. */
export interface OwnerCase {
  /** The stable check ID. It starts with `OWNER`. */
  readonly check: string;
  readonly ids: readonly string[];
  /** The workbooks, each built and opened fresh before the run. */
  readonly books: readonly FixtureWorkbook[];
  /** The result and the pinned work, fixed before the run. */
  readonly expected: { readonly result: unknown; readonly work: Readonly<Record<string, number>> };
  readonly run: (pkgs: readonly XlsxPackage[], call: Call, mark: Mark) => unknown;
}

// ---------------------------------------------------------------- generated workbooks

/** A cell format with the General number format, and one whose cells are not locked. */
const GENERAL_XF = '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>';
/** A cell format with the built-in date number format 14 (18.8.30). */
const DATE_XF =
  '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>';
const UNLOCKED_XF =
  '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0"/></xf>';

/**
 * The preview fixture with a range `A8:C10` on `Items` below both tables: a header row of a
 * shared string, a number with the General cell format 1, and the shared string `third`, then
 * two records.
 */
const headerBook = (third: string): FixtureWorkbook =>
  previewBook({
    strings: ['Code', third],
    rows:
      row(8, [c('A8', 0, { t: 's' }), c('B8', 2024, { s: 1 }), c('C8', 1, { t: 's' })]) +
      row(9, [c('A9', 'x'), c('B9', 1), c('C9', 'n')]) +
      row(10, [c('A10', 'y'), c('B10', 2), c('C10', 'm')]),
  });

/**
 * The preview fixture with extra rows on `Items` after its last row (6), shared strings, sheet
 * protection on `Items` before its other content, workbook protection, and the unlocked cell
 * format 1, whose number format is General.
 */
function previewBook(
  extra: {
    readonly rows?: string;
    readonly strings?: readonly string[];
    readonly protectSheet?: boolean;
    readonly protectBook?: boolean;
  } = {}
): FixtureWorkbook {
  const book = tablePreviewWorkbook();
  const [items, ...rest] = book.sheets;
  return {
    ...book,
    sheets: [
      {
        ...items!,
        rows: items!.rows + (extra.rows ?? ''),
        ...(extra.protectSheet ? { beforeMerges: '<sheetProtection sheet="1"/>' } : {}),
      },
      ...rest,
    ],
    ...(extra.strings ? { strings: extra.strings } : {}),
    styles: { ...book.styles, cellXfs: [UNLOCKED_XF] },
    ...(extra.protectBook ? { workbookProtection: 'lockStructure="1"' } : {}),
  };
}

/** A matching caption does not make the header formula safe to replace. */
function formulaHeader(): FixtureWorkbook {
  const book = previewBook();
  const [first, ...rest] = book.sheets;
  const rows = first!.rows.replace(
    c('G1', 'Rate'),
    '<c r="G1" t="str"><f>"Rate"</f><v>Rate</v></c>'
  );
  return { ...book, sheets: [{ ...first!, rows }, ...rest] };
}

/** One cell in row 9 of `Items`. */
const row9 = (cell: string) => ({ rows: row(9, [cell]) });

/** One sheet `S` with the table `Years` over `A1:B3`, whose headers are General numbers. */
const YEARS_TABLE =
  '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Years" displayName="Years" ref="A1:B3"><tableColumns count="2"><tableColumn id="1" name="2024"/><tableColumn id="2" name="2025"/></tableColumns></table>';
const yearsBook = (): FixtureWorkbook => ({
  sheets: [
    {
      name: 'S',
      rows:
        row(1, [c('A1', 2024, { s: 1 }), c('B1', 2025, { s: 1 })]) +
        row(2, [c('A2', 1), c('B2', 2)]) +
        row(3, [c('A3', 3), c('B3', 4)]),
      afterPageSetup: '<tableParts count="1"><tablePart r:id="rIdT1"/></tableParts>',
      rels: [
        [
          'rIdT1',
          'http://schemas.openxmlformats.org/officeDocument/2006/relationships/table',
          '../tables/table1.xml',
        ],
      ],
    },
  ],
  styles: { cellXfs: [GENERAL_XF, GENERAL_XF, DATE_XF] },
  extraParts: [
    [
      'xl/tables/table1.xml',
      'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml',
      new TextEncoder().encode(YEARS_TABLE),
    ],
  ],
});

/** The preview fixture with the stored text of `Items!B1` changed to `text`. */
function headerTextBook(text: string): FixtureWorkbook {
  const book = tablePreviewWorkbook();
  const [items, ...rest] = book.sheets;
  const from = c('B1', 'Qty');
  if (!items!.rows.includes(from)) throw new Error('the fixture has no header B1');
  return {
    ...book,
    sheets: [{ ...items!, rows: items!.rows.replace(from, c('B1', text)) }, ...rest],
  };
}

// ---------------------------------------------------------------- results

export const sheetPart = (pkg: XlsxPackage, sheet: string) =>
  sheetByName(workbookIndex(pkg)!, sheet)!.partName!;

/** The tables of a sheet: display name, range and column names. */
const tablesOf = (pkg: XlsxPackage, sheet: string) =>
  sheetTables(pkg, sheetPart(pkg, sheet)).tables.map((t) => [
    t.displayName,
    t.range,
    t.columns.map((col) => col.name),
  ]);

/** The result of `applyOps`: the refusal, or the tables of `sheet` after the ops. */
function opResult(r: ApplyResult, sheet: string) {
  if (!r.ok) return { refused: r.rejection.code, subject: r.rejection.subject ?? null };
  return { tables: tablesOf(r.pkg, sheet), inverse: r.inverse.map((o) => o.op) };
}

export const ops = (pkg: XlsxPackage, call: Call, list: readonly WorkbookOp[], sheet: string) =>
  opResult(call('applyOps', applyOps)(pkg, list), sheet);

/** One transaction on a new store over `pkg`: committed, or its refusal. */
export function transact(pkg: XlsxPackage, call: Call, list: readonly WorkbookOp[]) {
  const store = new WorkbookDocumentStore(pkg);
  const r = call('transact', (o: readonly WorkbookOp[]) => store.transact(o))(list);
  return r.ok
    ? { committed: r.revision }
    : { refused: r.rejection.code, subject: r.rejection.subject ?? null };
}

/**
 * `before` with the first sheet given the `x:sheetData` of `other`, as a new part object that
 * keeps every other child of the sheet, `x:tableParts` included, and has no record of changed
 * rows. So the table guard compares the header rows by their elements.
 */
function withRowsOf(before: XlsxPackage, other: XlsxPackage, mark: Mark): XlsxPackage {
  const name = sheetPart(before, 'Items');
  const part = before.parts.get(name)!;
  const source = other.parts.get(name)!;
  if (part.kind !== 'xml' || source.kind !== 'xml') throw new Error('the sheet is not XML');
  const data = source.xml.root.children.find(
    (n) => n.type === 'element' && n.local === 'sheetData'
  )!;
  const root = {
    ...part.xml.root,
    children: part.xml.root.children.map((n) =>
      n.type === 'element' && n.local === 'sheetData' ? data : n
    ),
  };
  const next: PackagePart = mark(
    { kind: 'xml', partName: name, xml: { ...part.xml, root } },
    `book0:${name}+book1:sheetData`
  );
  return withPart(before, next);
}

const ITEMS_TABLES = [
  ['Items', [0, 0, 5, 3], ['Item', 'Qty', 'Price', 'Total']],
  ['Rates', [0, 5, 2, 6], ['Code', 'Rate']],
];
/** The inverse of an op that writes parts only. */
const PARTS = ['restoreParts'];
const items = (rates: readonly unknown[] | null) =>
  rates ? [ITEMS_TABLES[0], rates] : [ITEMS_TABLES[0]];

/** The sites of an op that resolves its table. */
const RESOLVED = [APPLY_ONE, APPLY_TABLE_OP, RESOLVE];
/** The sites of a create that reaches the range check. */
const CREATE_RANGE = [APPLY_ONE, APPLY_TABLE_OP, CREATE, NAME, RANGE_SITE, RANGE_SHEET, LABEL];
const HEADER_READS = [
  NAMES_SHEET,
  NAMES_STYLES,
  NAMES_BOOK,
  HEADER_SHEET,
  TEXT_STYLES,
  TEXT_STRINGS,
  TEXT_FORMAT,
];

const CASES: readonly OwnerCase[] = [
  // ---------------------------------------------------------------- createTable
  {
    check: `${OWNER}.create.applied`,
    ids: [...CREATE_RANGE, ...HEADER_READS, LOCK_SHEET],
    books: [headerBook('Note')],
    // The range is compared with both tables, then three header cells are read once; the
    // number keeps its stored text. The inverse restores the parts.
    expected: {
      result: {
        tables: [...ITEMS_TABLES, ['Codes', [7, 0, 9, 2], ['Code', '2024', 'Note']]],
        inverse: ['restoreParts'],
      },
      work: { appliedOps: 1, refusedOps: 0, headerCellsRead: 3, rangeTablesCompared: 2 },
    },
    run: ([pkg], call) =>
      ops(
        pkg!,
        call,
        [{ op: 'createTable', sheet: 'Items', ref: 'A8:C10', name: 'Codes', hasHeaders: true }],
        'Items'
      ),
  },
  {
    check: `${OWNER}.create.repeated-header`,
    ids: [...CREATE_RANGE, ...HEADER_READS],
    books: [headerBook('code')],
    expected: {
      result: { refused: 'table-headers-invalid', subject: 'Items!C8' },
      work: { appliedOps: 0, refusedOps: 1, headerCellsRead: 3 },
    },
    run: ([pkg], call) =>
      ops(
        pkg!,
        call,
        [{ op: 'createTable', sheet: 'Items', ref: 'A8:C10', name: 'Codes', hasHeaders: true }],
        'Items'
      ),
  },
  {
    check: `${OWNER}.create.overlap`,
    ids: CREATE_RANGE,
    books: [previewBook()],
    // The range meets `Rates` after one comparison with `Items`; no header cell is read.
    expected: {
      result: { refused: 'table-overlap', subject: 'Rates' },
      work: { refusedOps: 1, rangeTablesCompared: 2, headerCellsRead: 0 },
    },
    run: ([pkg], call) =>
      ops(
        pkg!,
        call,
        [{ op: 'createTable', sheet: 'Items', ref: 'E1:F3', name: 'Extra', hasHeaders: true }],
        'Items'
      ),
  },
  {
    check: `${OWNER}.create.name-taken`,
    ids: [APPLY_ONE, APPLY_TABLE_OP, CREATE, NAME],
    books: [previewBook()],
    expected: {
      result: { refused: 'table-name-taken', subject: 'table Rates' },
      work: { refusedOps: 1, rangeTablesCompared: 0 },
    },
    run: ([pkg], call) =>
      ops(
        pkg!,
        call,
        [{ op: 'createTable', sheet: 'Log', ref: 'A6:B8', name: 'rates', hasHeaders: true }],
        'Log'
      ),
  },
  // ---------------------------------------------------------------- renameTable
  {
    check: `${OWNER}.rename.applied`,
    ids: [...RESOLVED, NAME, REFS_SHEET, REFS_BOOK, LOCK_SHEET],
    books: [previewBook()],
    // No formula names `Rates`: one defined name, three table formulas and six cell formulas read.
    expected: {
      result: { tables: items(['Prices', [0, 5, 2, 6], ['Code', 'Rate']]), inverse: PARTS },
      work: { appliedOps: 1, referenceFormulas: 10, referenceCellsVisited: 29 },
    },
    run: ([pkg], call) =>
      ops(
        pkg!,
        call,
        [{ op: 'renameTable', sheet: 'Items', table: 'Rates', name: 'Prices' }],
        'Items'
      ),
  },
  {
    check: `${OWNER}.rename.table-formula`,
    ids: [...RESOLVED, NAME, REFS_BOOK],
    books: [previewBook()],
    // The stored totals formula of `Items[Qty]` names the table: the cells are never visited.
    expected: {
      result: { refused: 'table-reference', subject: 'table Items column Qty' },
      work: { refusedOps: 1, referenceCellsVisited: 0 },
    },
    run: ([pkg], call) =>
      ops(
        pkg!,
        call,
        [{ op: 'renameTable', sheet: 'Items', table: 'Items', name: 'Orders' }],
        'Items'
      ),
  },
  {
    check: `${OWNER}.rename.cell-formula`,
    ids: [...RESOLVED, NAME, REFS_SHEET, REFS_BOOK],
    books: [previewBook({ ...row9(c('H9', 0, { f: 'SUM(Rates[Rate])' })) })],
    expected: {
      result: { refused: 'table-reference', subject: 'Items!H9' },
      work: { refusedOps: 1, referenceCellsVisited: 30 },
    },
    run: ([pkg], call) =>
      ops(
        pkg!,
        call,
        [{ op: 'renameTable', sheet: 'Items', table: 'Rates', name: 'Prices' }],
        'Items'
      ),
  },
  {
    check: `${OWNER}.rename.unknown-table`,
    ids: RESOLVED,
    books: [previewBook()],
    expected: { result: { refused: 'table-unknown', subject: 'Nope' }, work: { refusedOps: 1 } },
    run: ([pkg], call) =>
      ops(
        pkg!,
        call,
        [{ op: 'renameTable', sheet: 'Items', table: 'Nope', name: 'Prices' }],
        'Items'
      ),
  },
  // ---------------------------------------------------------------- appendTableRows, resizeTable
  {
    check: `${OWNER}.append.applied`,
    ids: [...RESOLVED, RANGE_SITE, RANGE_SHEET, LABEL, EMPTY_ROWS],
    books: [previewBook()],
    // Rows 4 and 5 hold cells, none in F:G.
    expected: {
      result: { tables: items(['Rates', [0, 5, 4, 6], ['Code', 'Rate']]), inverse: PARTS },
      work: { appliedOps: 1, appendRowsVisited: 2, appendCellsRead: 0 },
    },
    run: ([pkg], call) =>
      ops(
        pkg!,
        call,
        [{ op: 'appendTableRows', sheet: 'Items', table: 'Rates', count: 2 }],
        'Items'
      ),
  },
  {
    check: `${OWNER}.append.occupied`,
    ids: [...RESOLVED, RANGE_SITE, RANGE_SHEET, LABEL, EMPTY_ROWS],
    books: [previewBook(row9(c('G9', 1)))],
    expected: {
      result: { refused: 'table-range-invalid', subject: 'Items!G9' },
      work: { refusedOps: 1, appendRowsVisited: 4, appendCellsRead: 1 },
    },
    run: ([pkg], call) =>
      ops(
        pkg!,
        call,
        [{ op: 'appendTableRows', sheet: 'Items', table: 'Rates', count: 6 }],
        'Items'
      ),
  },
  {
    check: `${OWNER}.resize.applied`,
    ids: [...RESOLVED, RANGE_SITE, RANGE_SHEET, LABEL],
    books: [previewBook()],
    expected: {
      result: { tables: items(['Rates', [0, 5, 3, 6], ['Code', 'Rate']]), inverse: PARTS },
      work: { appliedOps: 1, rangeTablesCompared: 1 },
    },
    run: ([pkg], call) =>
      ops(
        pkg!,
        call,
        [{ op: 'resizeTable', sheet: 'Items', table: 'Rates', ref: 'F1:G4' }],
        'Items'
      ),
  },
  {
    check: `${OWNER}.resize.totals-row`,
    ids: RESOLVED,
    books: [previewBook()],
    expected: {
      result: { refused: 'table-unverified', subject: 'Items' },
      work: { refusedOps: 1, rangeTablesCompared: 0 },
    },
    run: ([pkg], call) =>
      ops(
        pkg!,
        call,
        [{ op: 'resizeTable', sheet: 'Items', table: 'Items', ref: 'A1:D8' }],
        'Items'
      ),
  },
  // ---------------------------------------------------------------- columns, convert, delete
  {
    check: `${OWNER}.rename-column.applied`,
    ids: [...RESOLVED, REFS_SHEET, REFS_BOOK],
    books: [previewBook()],
    // The column name, then its header cell: the undo restores the row and the written parts
    // first, then the table part.
    expected: {
      result: {
        tables: items(['Rates', [0, 5, 2, 6], ['Code', 'Ratio']]),
        inverse: ['restoreRow', 'restoreParts', 'restoreParts'],
      },
      work: { appliedOps: 1, headerCellsRead: 1, referenceCellsVisited: 29 },
    },
    run: ([pkg], call) =>
      ops(
        pkg!,
        call,
        [{ op: 'renameTableColumn', sheet: 'Items', table: 'Rates', column: 2, name: 'Ratio' }],
        'Items'
      ),
  },
  {
    check: `${OWNER}.rename-column.formula`,
    ids: [...RESOLVED, REFS_SHEET, REFS_BOOK, NAMES_SHEET],
    books: [formulaHeader()],
    expected: {
      result: { refused: 'table-headers-invalid', subject: 'Items!G1' },
      work: { refusedOps: 1, headerCellsRead: 1 },
    },
    run: ([pkg], call) =>
      ops(
        pkg!,
        call,
        [{ op: 'renameTableColumn', sheet: 'Items', table: 'Rates', column: 2, name: 'Ratio' }],
        'Items'
      ),
  },
  {
    check: `${OWNER}.convert.table-formula`,
    ids: [...RESOLVED, REFS_BOOK],
    books: [previewBook()],
    expected: {
      result: { refused: 'table-reference', subject: 'table Items column Qty' },
      work: { refusedOps: 1, referenceCellsVisited: 0 },
    },
    run: ([pkg], call) =>
      ops(pkg!, call, [{ op: 'convertTableToRange', sheet: 'Items', table: 'Items' }], 'Items'),
  },
  {
    check: `${OWNER}.convert.applied`,
    ids: [...RESOLVED, REFS_SHEET, REFS_BOOK],
    books: [previewBook()],
    expected: { result: { tables: items(null), inverse: PARTS }, work: { appliedOps: 1 } },
    run: ([pkg], call) =>
      ops(pkg!, call, [{ op: 'convertTableToRange', sheet: 'Items', table: 'Rates' }], 'Items'),
  },
  {
    // Only the exact confirmation shows the rows that the file hides.
    check: `${OWNER}.show.unconfirmed`,
    ids: RESOLVED,
    books: [previewBook()],
    expected: {
      result: { refused: 'table-destructive', subject: 'Rates' },
      work: { refusedOps: 1, filterRowsChanged: 0 },
    },
    run: ([pkg], call) =>
      ops(
        pkg!,
        call,
        [
          {
            op: 'showTableRows',
            sheet: 'Items',
            table: 'Rates',
            confirm: 'delete-values',
          } as unknown as WorkbookOp,
        ],
        'Items'
      ),
  },
  {
    check: `${OWNER}.delete.unconfirmed`,
    ids: RESOLVED,
    books: [previewBook()],
    expected: {
      result: { refused: 'table-destructive', subject: 'Rates' },
      work: { refusedOps: 1, referenceFormulas: 0 },
    },
    run: ([pkg], call) =>
      ops(
        pkg!,
        call,
        [
          {
            op: 'deleteTable',
            sheet: 'Items',
            table: 'Rates',
            confirm: 'keep',
          } as unknown as WorkbookOp,
        ],
        'Items'
      ),
  },
  {
    check: `${OWNER}.delete.applied`,
    ids: [...RESOLVED, REFS_SHEET, REFS_BOOK],
    books: [previewBook()],
    // The table part goes, then the values of its three rows.
    expected: {
      result: {
        tables: items(null),
        inverse: ['restoreRow', 'restoreRow', 'restoreRow', 'restoreParts'],
      },
      work: { appliedOps: 1 },
    },
    run: ([pkg], call) =>
      ops(
        pkg!,
        call,
        [{ op: 'deleteTable', sheet: 'Items', table: 'Rates', confirm: 'delete-values' }],
        'Items'
      ),
  },
  // ---------------------------------------------------------------- protection
  {
    check: `${OWNER}.lock.table-op`,
    ids: [LOCK_SHEET],
    books: [previewBook({ protectSheet: true })],
    expected: { result: { refused: 'locked', subject: null }, work: { tableOps: 0 } },
    run: ([pkg], call) =>
      ops(
        pkg!,
        call,
        [{ op: 'renameTable', sheet: 'Items', table: 'Rates', name: 'Prices' }],
        'Items'
      ),
  },
  {
    check: `${OWNER}.lock.workbook`,
    ids: [LOCK_BOOK],
    books: [previewBook({ protectBook: true })],
    expected: { result: { refused: 'locked', subject: null }, work: {} },
    run: ([pkg], call) => ops(pkg!, call, [{ op: 'addSheet', name: 'New', index: 2 }], 'Items'),
  },
  {
    check: `${OWNER}.lock.workbook-open`,
    ids: [LOCK_BOOK],
    books: [previewBook()],
    expected: { result: { tables: ITEMS_TABLES, inverse: PARTS }, work: {} },
    run: ([pkg], call) => ops(pkg!, call, [{ op: 'addSheet', name: 'New', index: 2 }], 'Items'),
  },
  {
    check: `${OWNER}.lock.value-locked`,
    ids: [LOCK_VALUE, LOCK_SHEET],
    books: [previewBook({ protectSheet: true, ...row9(c('H9', 'x', { s: 1 })) })],
    expected: { result: { refused: 'locked', subject: null }, work: {} },
    run: ([pkg], call) =>
      ops(
        pkg!,
        call,
        [{ op: 'setCellValue', sheet: 'Items', ref: 'A3', value: { type: 'number', value: 1 } }],
        'Items'
      ),
  },
  {
    check: `${OWNER}.lock.value-unlocked`,
    ids: [LOCK_VALUE],
    books: [previewBook({ protectSheet: true, ...row9(c('H9', 'x', { s: 1 })) })],
    expected: { result: { tables: ITEMS_TABLES, inverse: ['restoreRow'] }, work: {} },
    run: ([pkg], call) =>
      ops(
        pkg!,
        call,
        [{ op: 'setCellValue', sheet: 'Items', ref: 'H9', value: { type: 'number', value: 1 } }],
        'Items'
      ),
  },
  {
    check: `${OWNER}.lock.format-new`,
    ids: [LOCK_FORMAT],
    books: [previewBook({ protectSheet: true })],
    expected: { result: { refused: 'locked', subject: null }, work: {} },
    run: ([pkg], call) =>
      ops(pkg!, call, [{ op: 'setCellFormatIndex', sheet: 'Items', ref: 'A2', index: 1 }], 'Items'),
  },
  {
    check: `${OWNER}.lock.format-same`,
    ids: [LOCK_FORMAT],
    books: [previewBook({ protectSheet: true })],
    // The cell has the format already: nothing changes.
    expected: { result: { tables: ITEMS_TABLES, inverse: [] }, work: {} },
    run: ([pkg], call) =>
      ops(pkg!, call, [{ op: 'setCellFormatIndex', sheet: 'Items', ref: 'A2', index: 0 }], 'Items'),
  },
  // ---------------------------------------------------------------- the table guard
  {
    check: `${OWNER}.stage.record-edit`,
    ids: [STAGE],
    books: [previewBook()],
    // The changed row is a record: no header cell is compared.
    expected: {
      result: { committed: 1 },
      work: { guardSheets: 1, guardTables: 2, headerTablesChecked: 0, headerCellsCompared: 0 },
    },
    run: ([pkg], call) =>
      transact(pkg!, call, [
        { op: 'setCellValue', sheet: 'Items', ref: 'B3', value: { type: 'number', value: 9 } },
      ]),
  },
  {
    check: `${OWNER}.stage.header-edit`,
    ids: [STAGE, EDIT_OLD, EDIT_NEW, EDIT_BOOK],
    books: [previewBook()],
    expected: {
      result: { refused: 'table-header', subject: 'Items!B1' },
      work: { guardSheets: 1, headerTablesChecked: 1, headerCellsCompared: 1 },
    },
    run: ([pkg], call) =>
      transact(pkg!, call, [
        {
          op: 'setCellValue',
          sheet: 'Items',
          ref: 'B1',
          value: { type: 'string', value: 'Quantity' },
        },
      ]),
  },
  {
    check: `${OWNER}.stage.header-same`,
    ids: [STAGE, EDIT_OLD, EDIT_NEW, EDIT_BOOK],
    books: [previewBook()],
    // Row 1 is new for both tables; only `B1` is a new cell element.
    expected: {
      result: { committed: 1 },
      work: { guardSheets: 1, headerTablesChecked: 2, headerCellsCompared: 1 },
    },
    run: ([pkg], call) =>
      transact(pkg!, call, [
        { op: 'setCellValue', sheet: 'Items', ref: 'B1', value: { type: 'string', value: 'Qty' } },
      ]),
  },
  {
    check: `${OWNER}.stage.number-header-general`,
    ids: [STAGE, EDIT_OLD, EDIT_NEW, EDIT_STYLES, EDIT_BOOK],
    books: [yearsBook()],
    // Another General cell format: the cell element changes, its text stays `2024`.
    expected: {
      result: { committed: 1 },
      work: { headerTablesChecked: 1, headerCellsCompared: 1 },
    },
    run: ([pkg], call) =>
      transact(pkg!, call, [{ op: 'setCellFormatIndex', sheet: 'S', ref: 'A1', index: 2 }]),
  },
  {
    check: `${OWNER}.stage.number-header-date`,
    ids: [STAGE, EDIT_OLD, EDIT_NEW, EDIT_STYLES, EDIT_BOOK],
    books: [yearsBook()],
    // A date format shows other text than the column name, so the header no longer matches.
    expected: {
      result: { refused: 'table-header', subject: 'S!A1' },
      work: { headerTablesChecked: 1, headerCellsCompared: 1 },
    },
    run: ([pkg], call) =>
      transact(pkg!, call, [{ op: 'setCellFormatIndex', sheet: 'S', ref: 'A1', index: 3 }]),
  },
  {
    check: `${OWNER}.stage.number-header-changed`,
    ids: [STAGE, EDIT_OLD, EDIT_NEW, EDIT_STYLES, EDIT_BOOK],
    books: [yearsBook()],
    expected: {
      result: { refused: 'table-header', subject: 'S!A1' },
      work: { headerTablesChecked: 1, headerCellsCompared: 1 },
    },
    run: ([pkg], call) =>
      transact(pkg!, call, [
        { op: 'setCellValue', sheet: 'S', ref: 'A1', value: { type: 'number', value: 2030 } },
      ]),
  },
  {
    check: `${OWNER}.guard.rows-same-text`,
    ids: [GUARD_ROWS, ROWS_OLD, ROWS_NEW, EDIT_OLD, EDIT_NEW],
    books: [previewBook(), headerTextBook('Qty')],
    // No record of changed rows: the guard compares the header row elements, which differ, and
    // the check compares each header cell of both tables.
    expected: {
      result: null,
      work: { guardSheets: 1, guardTables: 2, headerTablesChecked: 2, headerCellsCompared: 6 },
    },
    run: ([before, other], call, mark) =>
      call('tableGuardRejection', tableGuardRejection)(before!, withRowsOf(before!, other!, mark), [
        sheetPart(before!, 'Items'),
      ]) ?? null,
  },
  {
    check: `${OWNER}.guard.rows-new-text`,
    ids: [GUARD_ROWS, ROWS_OLD, ROWS_NEW, EDIT_OLD, EDIT_NEW],
    books: [previewBook(), headerTextBook('Quantity')],
    expected: {
      result: 'table-header Items!B1',
      work: { guardSheets: 1, guardTables: 2, headerTablesChecked: 1, headerCellsCompared: 2 },
    },
    run: ([before, other], call, mark) => {
      const r = call('tableGuardRejection', tableGuardRejection)(
        before!,
        withRowsOf(before!, other!, mark),
        [sheetPart(before!, 'Items')]
      );
      return r ? `${r.code} ${r.subject}` : null;
    },
  },
];

/**
 * The cases above, then the cases of the cell index reads that the table ops reach through
 * `listBlocker` and `headerCellsChanged` (`site-cases.ts`), then the cases of the style and
 * workbook reads of the header text, the header guard and the sheet list check
 * (`format-cases.ts`), then the record sorts (`sort-cases.ts`).
 */
export const SOURCE_CASES: readonly OwnerCase[] = [
  ...CASES,
  ...SITE_CASES,
  ...FORMAT_CASES,
  ...SORT_CASES,
  ...FILTER_CASES,
  ...LIST_FILTER_CASES,
  ...LIST_SORT_CASES,
];
export const CHECK_IDS: readonly string[] = SOURCE_CASES.map((k) => k.check);
