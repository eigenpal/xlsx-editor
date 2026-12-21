// The checks of the style and workbook reads that the table ops reach through the header text of
// a new table, the header guard of a wrapped table list, and the sheet list check (change
// `workbook-table-editing`, task 2.1; work check `table.filter` of
// `openspec/changes/workbook-pro-modules/work-checks.md`):
//
// - `headerText` (`table-edit/validate-headers.ts`) reads the number format of a header cell on
//   four paths: an inline string, a shared string and a `str` text through `shown` and
//   `showsText`, and a number through `showsNumber`. Each path asks `numberFormat`, which reads the workbook index and the
//   style lists. A text shows as stored with a built-in format, or with the custom code `@` or
//   `General`; a number only with `numFmtId` 0 whose code, if any, is `General`.
// - `sameNumberFormat` compares the number format of a header cell before and after an edit, for
//   the guard of a table list inside `mc:AlternateContent` (`header-guard.ts`), which refuses a
//   changed header cell without the full header check.
// - `workbookBlocker` (`table-edit/apply.ts`) refuses every table op on a workbook whose sheet list
//   holds Markup Compatibility content, and `createTable` finds the worksheet of a new table in
//   the workbook index.
//
// Each check pairs the content that its site must read at one place with a case where the content
// is absent or at another place: a decorating format on the header cell or on a record cell, a
// date format on a header cell or on a cell outside the table, Markup Compatibility content in the
// sheet list or after it. So a site that is not reached, or that reads the wrong cell or element,
// changes the outcome. The style caches are kept for each style sheet root: a second header read of
// the same root reads no custom code again (warm), and a read of an equal copy reads each again
// (cold). The pinned counts are exact.
//
// ECMA-376 Part 1: the header cell (`x:c`, `CT_Cell`, 18.3.1.4) with an inline string (`x:is`,
// `CT_Rst`, 18.3.1.53), `@t` `s` (18.4.9), `str` or a number (`ST_CellType`, 18.18.11), and `@s`, the index of an `x:xf` of `x:cellXfs` (18.8.10); the
// `@numFmtId` of that `x:xf`, a built-in format or an `x:numFmt` (`CT_NumFmt`, 18.8.30) of
// `x:numFmts` (18.8.31); `x:sheets` (18.2.20); the table (`x:table`, `CT_Table`, 18.5.1.2) and its
// column names (`x:tableColumn/@name`, `CT_TableColumn`, 18.5.1.3). Markup Compatibility: ECMA-376
// Part 3, 7.5.

import { c, row, type FixtureWorkbook } from '../../../fixtures/builder.ts';
import type {
  PackagePart,
  XlsxPackage,
} from '../../../../packages/core/src/store/package/package.ts';
import { withPart } from '../../../../packages/core/src/store/store/cells.ts';
import {
  applyOps,
  type ApplyResult,
  type WorkbookOp,
} from '../../../../packages/core/src/store/store/ops.ts';
import { sheetTables } from '../../../../packages/core/src/store/workbook/table-index.ts';
import {
  sheetByName,
  workbookIndex,
} from '../../../../packages/core/src/store/workbook/workbook-index.ts';
import type { Call, Mark, OwnerCase } from './cases.ts';
import { siteBook, siteOps, siteTransact } from './site-cases.ts';
import {
  APPLY_ONE,
  APPLY_ONE_CREATE,
  APPLY_TABLE_OP,
  BOOK_BLOCKER,
  CREATE,
  FORMAT_BOOK,
  FORMAT_STYLES,
  OWNER,
  SAME_AFTER_BOOK,
  SAME_AFTER_FORMAT,
  SAME_AFTER_STYLES,
  SAME_BEFORE_BOOK,
  SAME_BEFORE_FORMAT,
  SAME_BEFORE_STYLES,
  SHOWN_BOOK,
  SHOWN_STYLES,
  SHOWS_NUMBER_BOOK,
  SHOWS_NUMBER_STYLES,
  SHOWS_TEXT_BOOK,
  SHOWS_TEXT_STYLES,
  TEXT_FORMAT,
  TEXT_NUMBER_BOOK,
  TEXT_NUMBER_STYLES,
  TEXT_SHARED_BOOK,
  TEXT_SHARED_STYLES,
  TEXT_STR_BOOK,
  TEXT_STR_STYLES,
  TEXT_STRINGS,
  TEXT_STYLES,
} from './sites.ts';

// ---------------------------------------------------------------- generated workbooks

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
/** Markup Compatibility content with no SpreadsheetML element in it. */
const WRAPPER = `<mc:AlternateContent xmlns:mc="${MC}"><mc:Fallback/></mc:AlternateContent>`;

/** The custom codes: `@` shows the text; `"No. "@` decorates it (18.8.31). */
const TEXT_CODE = '<numFmt numFmtId="164" formatCode="@"/>';
const DECORATED_CODE = '<numFmt numFmtId="165" formatCode="&quot;No. &quot;@"/>';
const NUMFMTS = [TEXT_CODE, DECORATED_CODE];

const xf = (numFmtId: number, extra = '') =>
  `<xf numFmtId="${numFmtId}" fontId="0" fillId="0" borderId="0" xfId="0"${extra}/>`;
/** The cell formats after the default (index 0, General), by their index. */
const XF = { text: 1, decorated: 2, builtin: 3, general: 4, date: 5, missing: 9 } as const;
const CELL_XFS = [
  xf(164, ' applyNumberFormat="1"'),
  xf(165, ' applyNumberFormat="1"'),
  xf(1, ' applyNumberFormat="1"'),
  // Another General format: only the alignment differs from the default.
  xf(0, ' applyAlignment="1"'),
  xf(14, ' applyNumberFormat="1"'),
];

/** How the header cells of `S!A1:C1` store their text. */
type Kind = 'inline' | 'shared' | 'str' | 'number';

interface BookOptions {
  /** The cell format of the header cell `C1`. */
  readonly c1?: number;
  /** The cell format of the record cell `C2`. */
  readonly c2?: number;
  /** The value of `C1`, in place of the third header. */
  readonly c1Value?: string | number;
  readonly numFmts?: readonly string[];
  readonly cellXfs?: readonly string[];
  /** A second header row in `E1:G1`, for a second table. */
  readonly second?: boolean;
}

/** The header cells of one kind, the third with the format `s` and the value `third`. */
function headers(kind: Kind, s: number, third?: string | number): string[] {
  if (kind === 'inline')
    return [c('A1', 'Name'), c('B1', 'Kind'), c('C1', String(third ?? 'Note'), { s })];
  if (kind === 'shared')
    return [c('A1', 0, { t: 's' }), c('B1', 1, { t: 's' }), c('C1', 2, { t: 's', s })];
  if (kind === 'str')
    return [
      c('A1', 'Name', { t: 'str' }),
      c('B1', 'Kind', { t: 'str' }),
      c('C1', third ?? 'Note', { t: 'str', s }),
    ];
  return [c('A1', 2024), c('B1', 2025), c('C1', third ?? 2026, { s })];
}

/**
 * The worksheet `S` with header cells of one kind in `A1:C1` and records in rows 2 and 3, and the
 * worksheet `T` with one cell.
 */
export function formatBook(kind: Kind, o: BookOptions = {}): FixtureWorkbook {
  const second = o.second
    ? [c('E1', 'Code', { t: 'str' }), c('F1', 'Rate', { t: 'str' }), c('G1', 'Sum', { t: 'str' })]
    : [];
  const records = (r: number, s?: number) =>
    row(r, [
      c(`A${r}`, r),
      c(`B${r}`, r * 2),
      c(`C${r}`, r * 3, s === undefined ? {} : { s }),
      ...(o.second ? [c(`E${r}`, r), c(`F${r}`, r), c(`G${r}`, r)] : []),
    ]);
  return {
    sheets: [
      {
        name: 'S',
        rows:
          row(1, [...headers(kind, o.c1 ?? 0, o.c1Value), ...second]) +
          records(2, o.c2) +
          records(3),
      },
      { name: 'T', rows: row(1, [c('A1', 1)]) },
    ],
    ...(kind === 'shared' ? { strings: ['Name', 'Kind', 'Note'] } : {}),
    styles: { numFmts: o.numFmts ?? NUMFMTS, cellXfs: o.cellXfs ?? CELL_XFS },
  };
}

// ---------------------------------------------------------------- results

const partOf = (pkg: XlsxPackage, sheet: string) =>
  sheetByName(workbookIndex(pkg)!, sheet)!.partName!;

/** The refusal of an op, or the tables of `S` with their column names and the inverse ops. */
function result(r: ApplyResult) {
  if (!r.ok) return { refused: r.rejection.code, subject: r.rejection.subject ?? null };
  return {
    tables: sheetTables(r.pkg, partOf(r.pkg, 'S')).tables.map((t) => [
      t.displayName,
      t.range,
      t.columns.map((col) => col.name),
    ]),
    inverse: r.inverse.map((o) => o.op),
  };
}

const create = (name: string, ref: string): WorkbookOp => ({
  op: 'createTable',
  sheet: 'S',
  ref,
  name,
  hasHeaders: true,
});
const HEADS = create('Heads', 'A1:C3');
const MORE = create('More', 'E1:G3');

/** Each part of `after` that `before` does not hold, marked with its origin for the digest. */
function markWritten(before: XlsxPackage, after: XlsxPackage, mark: Mark, label: string): void {
  for (const [name, part] of after.parts)
    if (before.parts.get(name) !== part) mark(part, `book0:${name}+${label}`);
}

/** `pkg` with an equal copy of its style sheet: a new root, so each style cache starts cold. */
function copiedStyles(pkg: XlsxPackage, mark: Mark): XlsxPackage {
  const name = workbookIndex(pkg)!.stylesPart!;
  const part = pkg.parts.get(name)!;
  if (part.kind !== 'xml') throw new Error('the style sheet is not XML');
  const copy: PackagePart = mark(
    { ...part, xml: { ...part.xml, root: { ...part.xml.root } } },
    `book0:${name}+copy`
  );
  return withPart(pkg, copy);
}

/**
 * Two creates in a row: `Heads`, then `More` on the result. With `cold`, the second create reads
 * an equal copy of the style sheet.
 */
function twoCreates(pkg: XlsxPackage, call: Call, mark: Mark, cold: boolean) {
  const apply = call('applyOps', applyOps);
  const first = apply(pkg, [HEADS]);
  if (!first.ok) return result(first);
  markWritten(pkg, first.pkg, mark, 'heads');
  return result(apply(cold ? copiedStyles(first.pkg, mark) : first.pkg, [MORE]));
}

// ---------------------------------------------------------------- cases

/** The sites of each header path: the path, its helpers, and `numberFormat`. */
const FORMAT = [FORMAT_STYLES, FORMAT_BOOK];
const TEXT_SHOWN = [SHOWN_STYLES, SHOWN_BOOK, SHOWS_TEXT_STYLES, SHOWS_TEXT_BOOK, ...FORMAT];
/** The inline string path (`TEXT_STYLES`, `TEXT_STRINGS`: styles :1 and book :1). */
const INLINE_PATH = [TEXT_STYLES, TEXT_STRINGS, ...TEXT_SHOWN];
/** The shared string path, with the read of the shared string table (`TEXT_FORMAT`, book :2). */
const SHARED_PATH = [TEXT_SHARED_STYLES, TEXT_SHARED_BOOK, TEXT_FORMAT, ...TEXT_SHOWN];
const STR_PATH = [TEXT_STR_STYLES, TEXT_STR_BOOK, ...TEXT_SHOWN];
const NUMBER_PATH = [
  TEXT_NUMBER_STYLES,
  TEXT_NUMBER_BOOK,
  SHOWS_NUMBER_STYLES,
  SHOWS_NUMBER_BOOK,
  ...FORMAT,
];
/** The book reads of the text path when `numberFormat` stops before the style lists. */
const STR_BOOK_ONLY = [TEXT_STR_BOOK, SHOWN_BOOK, SHOWS_TEXT_BOOK, FORMAT_BOOK];
const SAME = [
  SAME_AFTER_BOOK,
  SAME_BEFORE_BOOK,
  SAME_BEFORE_STYLES,
  SAME_BEFORE_FORMAT,
  SAME_AFTER_STYLES,
  SAME_AFTER_FORMAT,
];

/** A case that creates `Heads` over `S!A1:C3` through `applyOps`. */
export function headerCase(
  name: string,
  ids: readonly string[],
  book: FixtureWorkbook,
  expected: OwnerCase['expected']
): OwnerCase {
  return {
    check: `${OWNER}.${name}`,
    ids,
    books: [book],
    expected,
    run: ([pkg], call) => result(call('applyOps', applyOps)(pkg!, [HEADS])),
  };
}

/** `Heads` with its three column names. */
const heads = (names: readonly string[]) => ({
  tables: [['Heads', [0, 0, 2, 2], names]],
  inverse: ['restoreParts'],
});
const invalid = (cell: string) => ({ refused: 'table-headers-invalid', subject: `S!${cell}` });
/** The work of one create: applied or refused, the header cells read, the custom codes read. */
const work = (applied: boolean, cells: number, codes: number) => ({
  appliedOps: applied ? 1 : 0,
  refusedOps: applied ? 0 : 1,
  headerCellsRead: cells,
  formatCodesRead: codes,
});
const TEXT_NAMES = ['Name', 'Kind', 'Note'];
const NUMBER_NAMES = ['2024', '2025', '2026'];

/** The wrapped table list of `siteBook`, with a date format as cell format 3. */
export const wrappedDateBook = (): FixtureWorkbook => ({
  ...siteBook('wrapped-list'),
  styles: { cellXfs: [xf(0), xf(0), xf(14, ' applyNumberFormat="1"')] },
});
/** A new cell format of one cell of `S`. */
export const formatOf = (ref: string, index: number): WorkbookOp => ({
  op: 'setCellFormatIndex',
  sheet: 'S',
  ref,
  index,
});

/** A guard case: one edit through the store on `wrappedDateBook`. */
export function sameCase(
  name: string,
  edit: WorkbookOp,
  expected: OwnerCase['expected']
): OwnerCase {
  return {
    check: `${OWNER}.${name}`,
    ids: SAME,
    books: [wrappedDateBook()],
    expected,
    run: ([pkg], call) => siteTransact(pkg!, call, [edit]),
  };
}

/** `siteBook` with Markup Compatibility content in the sheet list, after it, or nowhere. */
export function sheetListBook(at: 'sheets' | 'after' | 'none'): FixtureWorkbook {
  return {
    ...siteBook('plain'),
    ...(at === 'sheets' ? { extraSheets: WRAPPER } : {}),
    ...(at === 'after' ? { afterCalcPr: WRAPPER } : {}),
  };
}

const RENAME: WorkbookOp = { op: 'renameTable', sheet: 'S', table: 'Years', name: 'Spans' };
const CREATE_CODES = (sheet: string): WorkbookOp => ({
  op: 'createTable',
  sheet,
  ref: 'D5:E6',
  name: 'Codes',
  hasHeaders: true,
});
/** A case that runs one op on `book` through `applyOps`, with the results of `siteOps`. */
export function bookCase(
  name: string,
  ids: readonly string[],
  book: FixtureWorkbook,
  op: WorkbookOp,
  expected: OwnerCase['expected']
): OwnerCase {
  return {
    check: `${OWNER}.${name}`,
    ids,
    books: [book],
    expected,
    run: ([pkg], call) => siteOps(pkg!, call, [op]),
  };
}

const BLOCKED = [BOOK_BLOCKER, APPLY_ONE, APPLY_TABLE_OP];
const CREATE_READ = [APPLY_ONE_CREATE, CREATE];
const RENAMED = { tables: [['Spans', [0, 0, 2, 1]]], inverse: ['restoreParts'] };

// The pinned work is counted by hand from the source:
// - `headerCellsRead`: one for each header cell that `headerNames` reads, left to right, up to the
//   first refused cell.
// - `formatCodesRead`: each `x:numFmt` of a style sheet root, read once by `sharedIds` when the
//   first cell of that root reaches it (two in the default book). A refusal before `sharedIds`
//   (an ambiguous style sheet) reads none.
// - `guardHeaderCells`: each header cell of the wrapped table that the guard compares, up to the
//   first changed one. `guardWrapped`: the one sheet whose table list is wrapped.
export const FORMAT_CASES: readonly OwnerCase[] = [
  // ---------------------------------------------------------------- the inline string path
  headerCase('headers.inline-shown', INLINE_PATH, formatBook('inline', { c1: XF.text }), {
    result: heads(TEXT_NAMES),
    work: work(true, 3, 2),
  }),
  headerCase('headers.inline-decorated', INLINE_PATH, formatBook('inline', { c1: XF.decorated }), {
    result: invalid('C1'),
    work: work(false, 3, 2),
  }),
  // ---------------------------------------------------------------- the shared string path
  headerCase('headers.shared-shown', SHARED_PATH, formatBook('shared', { c1: XF.text }), {
    result: heads(TEXT_NAMES),
    work: work(true, 3, 2),
  }),
  headerCase('headers.shared-decorated', SHARED_PATH, formatBook('shared', { c1: XF.decorated }), {
    result: invalid('C1'),
    work: work(false, 3, 2),
  }),
  // ---------------------------------------------------------------- the `str` path
  // A built-in number format shows a text as stored (its text section is `@`).
  headerCase('headers.str-builtin', STR_PATH, formatBook('str', { c1: XF.builtin }), {
    result: heads(TEXT_NAMES),
    work: work(true, 3, 2),
  }),
  headerCase('headers.str-decorated', STR_PATH, formatBook('str', { c1: XF.decorated }), {
    result: invalid('C1'),
    work: work(false, 3, 2),
  }),
  // The custom code `General`, in any case, shows the text; ` General` adds a space.
  headerCase(
    'headers.str-general-code',
    STR_PATH,
    formatBook('str', {
      c1: XF.text,
      numFmts: ['<numFmt numFmtId="164" formatCode="general"/>', DECORATED_CODE],
    }),
    { result: heads(TEXT_NAMES), work: work(true, 3, 2) }
  ),
  headerCase(
    'headers.str-spaced-code',
    STR_PATH,
    formatBook('str', {
      c1: XF.text,
      numFmts: ['<numFmt numFmtId="164" formatCode=" General"/>', DECORATED_CODE],
    }),
    { result: invalid('C1'), work: work(false, 3, 2) }
  ),
  // The exact width of a column name: 255 characters, then a refusal.
  headerCase(
    'headers.str-255',
    STR_PATH,
    formatBook('str', { c1: XF.text, c1Value: 'w'.repeat(255) }),
    { result: heads(['Name', 'Kind', 'w'.repeat(255)]), work: work(true, 3, 2) }
  ),
  headerCase(
    'headers.str-256',
    STR_PATH,
    formatBook('str', { c1: XF.text, c1Value: 'w'.repeat(256) }),
    { result: invalid('C1'), work: work(false, 3, 2) }
  ),
  // ---------------------------------------------------------------- the number path
  headerCase('headers.number-general', NUMBER_PATH, formatBook('number', { c1: XF.general }), {
    result: heads(NUMBER_NAMES),
    work: work(true, 3, 2),
  }),
  headerCase('headers.number-builtin', NUMBER_PATH, formatBook('number', { c1: XF.builtin }), {
    result: invalid('C1'),
    work: work(false, 3, 2),
  }),
  // The exact width of a number header: 11 characters, then a refusal before the format read.
  headerCase('headers.number-11', NUMBER_PATH, formatBook('number', { c1Value: 12345678901 }), {
    result: heads(['2024', '2025', '12345678901']),
    work: work(true, 3, 2),
  }),
  headerCase('headers.number-12', NUMBER_PATH, formatBook('number', { c1Value: 123456789012 }), {
    result: invalid('C1'),
    work: work(false, 3, 2),
  }),
  // A custom code for `numFmtId` 0 replaces General (18.8.31): `0.00` refuses the first header.
  headerCase(
    'headers.number-general-replaced',
    NUMBER_PATH,
    formatBook('number', {
      numFmts: [...NUMFMTS, '<numFmt numFmtId="0" formatCode="0.00"/>'],
    }),
    { result: invalid('A1'), work: work(false, 1, 3) }
  ),
  headerCase(
    'headers.number-general-named',
    NUMBER_PATH,
    formatBook('number', {
      numFmts: [...NUMFMTS, '<numFmt numFmtId="0" formatCode="GENERAL"/>'],
    }),
    { result: heads(NUMBER_NAMES), work: work(true, 3, 3) }
  ),
  // ---------------------------------------------------------------- style sheet choices
  // Two `x:numFmt` share the id of the format of `C1`: it has no single code.
  headerCase(
    'headers.styles-shared-id',
    STR_PATH,
    formatBook('str', {
      c1: XF.text,
      numFmts: [TEXT_CODE, DECORATED_CODE, '<numFmt numFmtId="164" formatCode="@"/>'],
    }),
    { result: invalid('C1'), work: work(false, 3, 3) }
  ),
  headerCase('headers.styles-missing-xf', STR_PATH, formatBook('str', { c1: XF.missing }), {
    result: invalid('C1'),
    work: work(false, 3, 2),
  }),
  // `x:cellXfs` holds Markup Compatibility content: no cell has a single format, so the first
  // header is refused before the style lists and the custom codes are read.
  headerCase(
    'headers.styles-ambiguous',
    STR_BOOK_ONLY,
    formatBook('str', { cellXfs: [...CELL_XFS, WRAPPER] }),
    { result: invalid('A1'), work: work(false, 1, 0) }
  ),
  // ---------------------------------------------------------------- warm and cold style caches
  // The second create reads the same style sheet root: no custom code is read again.
  {
    check: `${OWNER}.headers.styles-warm`,
    ids: STR_PATH,
    books: [formatBook('str', { c1: XF.text, second: true })],
    expected: {
      result: {
        tables: [
          ['Heads', [0, 0, 2, 2], TEXT_NAMES],
          ['More', [0, 4, 2, 6], ['Code', 'Rate', 'Sum']],
        ],
        inverse: ['restoreParts'],
      },
      work: { appliedOps: 2, refusedOps: 0, headerCellsRead: 6, formatCodesRead: 2 },
    },
    run: ([pkg], call, mark) => twoCreates(pkg!, call, mark, false),
  },
  // The second create reads an equal copy: each custom code is read again.
  {
    check: `${OWNER}.headers.styles-cold`,
    ids: STR_PATH,
    books: [formatBook('str', { c1: XF.text, second: true })],
    expected: {
      result: {
        tables: [
          ['Heads', [0, 0, 2, 2], TEXT_NAMES],
          ['More', [0, 4, 2, 6], ['Code', 'Rate', 'Sum']],
        ],
        inverse: ['restoreParts'],
      },
      work: { appliedOps: 2, refusedOps: 0, headerCellsRead: 6, formatCodesRead: 4 },
    },
    run: ([pkg], call, mark) => twoCreates(pkg!, call, mark, true),
  },
  // ---------------------------------------------------------------- sameNumberFormat
  // Another General format: the header cell keeps its value, so the guard compares both cells.
  sameCase('same.general', formatOf('A1', 2), {
    result: { committed: 1 },
    work: { guardSheets: 1, guardWrapped: 1, guardHeaderCells: 2, headerTablesChecked: 0 },
  }),
  // A date format shows other text: the first header cell changed.
  sameCase('same.date', formatOf('A1', 3), {
    result: { refused: 'table-unverified', subject: 'part', reason: 'header-cell' },
    work: { guardSheets: 1, guardWrapped: 1, guardHeaderCells: 1, headerTablesChecked: 0 },
  }),
  // ---------------------------------------------------------------- workbookBlocker, createTable
  bookCase('workbook.sheets-wrapped', BLOCKED, sheetListBook('sheets'), RENAME, {
    result: { refused: 'table-unverified', subject: 'part', reason: 'other' },
    work: { appliedOps: 0, refusedOps: 1, referenceFormulas: 0 },
  }),
  bookCase('workbook.sheets-plain', BLOCKED, sheetListBook('none'), RENAME, {
    result: RENAMED,
    work: { appliedOps: 1, refusedOps: 0 },
  }),
  bookCase('create.unknown-sheet', CREATE_READ, siteBook('plain'), CREATE_CODES('Nope'), {
    result: { refused: 'unknown-sheet', subject: 'Nope', reason: 'other' },
    work: { appliedOps: 0, refusedOps: 1, sheetIndexBuilds: 0, headerCellsRead: 0 },
  }),
  bookCase('create.known-sheet', CREATE_READ, siteBook('plain'), CREATE_CODES('S'), {
    result: {
      tables: [
        ['Years', [0, 0, 2, 1]],
        ['Codes', [4, 3, 5, 4]],
      ],
      inverse: ['restoreParts'],
    },
    work: { appliedOps: 1, refusedOps: 0, headerCellsRead: 2 },
  }),
];

// ---------------------------------------------------------------- fault controls

const caseOf = (name: string): OwnerCase => {
  const found = FORMAT_CASES.filter((k) => k.check === `${OWNER}.${name}`);
  if (found.length !== 1) throw new Error('a fault control names no single check');
  return found[0]!;
};
const onBook = (name: string, book: FixtureWorkbook): OwnerCase => ({
  ...caseOf(name),
  books: [book],
});
const withEdit = (name: string, edit: WorkbookOp): OwnerCase => ({
  ...caseOf(name),
  run: ([pkg], call) => siteTransact(pkg!, call, [edit]),
});
const withOp = (name: string, op: WorkbookOp): OwnerCase => ({
  ...caseOf(name),
  run: ([pkg], call) => siteOps(pkg!, call, [op]),
});

/**
 * The controls of the cases above, by the rule of `faults.ts`: a refusal check with one defect,
 * the content absent or at another place, keeps its expected outcome and must observe another.
 */
export const FORMAT_FAULTS: readonly (readonly [string, () => OwnerCase])[] = [
  ['inline-format-absent', () => onBook('headers.inline-decorated', formatBook('inline'))],
  [
    'inline-format-record',
    () => onBook('headers.inline-decorated', formatBook('inline', { c2: XF.decorated })),
  ],
  ['shared-format-absent', () => onBook('headers.shared-decorated', formatBook('shared'))],
  [
    'shared-format-record',
    () => onBook('headers.shared-decorated', formatBook('shared', { c2: XF.decorated })),
  ],
  ['str-format-absent', () => onBook('headers.str-decorated', formatBook('str'))],
  [
    'str-format-record',
    () => onBook('headers.str-decorated', formatBook('str', { c2: XF.decorated })),
  ],
  ['number-format-absent', () => onBook('headers.number-builtin', formatBook('number'))],
  [
    'number-format-record',
    () => onBook('headers.number-builtin', formatBook('number', { c2: XF.builtin })),
  ],
  ['general-code-absent', () => onBook('headers.number-general-replaced', formatBook('number'))],
  [
    'shared-id-absent',
    () => onBook('headers.styles-shared-id', formatBook('str', { c1: XF.text })),
  ],
  ['styles-wrapper-absent', () => onBook('headers.styles-ambiguous', formatBook('str'))],
  [
    'warm-styles-copied',
    () => ({
      ...caseOf('headers.styles-warm'),
      run: ([pkg], call, mark) => twoCreates(pkg!, call, mark, true),
    }),
  ],
  ['same-format-absent', () => withEdit('same.date', formatOf('A1', 2))],
  ['same-format-outside', () => withEdit('same.date', formatOf('C1', 3))],
  ['same-format-record', () => withEdit('same.date', formatOf('A2', 3))],
  ['sheet-list-absent', () => onBook('workbook.sheets-wrapped', sheetListBook('none'))],
  ['sheet-list-after', () => onBook('workbook.sheets-wrapped', sheetListBook('after'))],
  ['create-sheet-other', () => withOp('create.unknown-sheet', CREATE_CODES('T'))],
];
