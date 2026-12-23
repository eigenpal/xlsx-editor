// The table.filter work check of sortWorksheetFilter (change `workbook-table-editing`, task 2.2).
// The sheet `Bank` is a made-up list of payments with the filter of the worksheet
// (x:autoFilter, CT_AutoFilter, ECMA-376 Part 1, 18.3.1.2) and no table. The amount column is
// offset 3 of the range (x:filterColumn/@colId, CT_FilterColumn, 18.3.2.7).
//
// The sort must read one key of each stored row (x:row, CT_Row, 18.3.1.73), also when the range
// names every row of the grid, and write no x:sortState (CT_SortState, 18.3.1.92). Each result
// holds the payment, the amount and the hidden flag of each row, so a split record changes it.

import { c, row, type FixtureWorkbook } from '../../../fixtures/builder.ts';
import { xmlPartOf } from '../../../../packages/core/src/store/package/package.ts';
import {
  attr,
  child,
  children,
  path,
  textOf,
} from '../../../../packages/core/src/store/package/query.ts';
import { WorkbookDocumentStore } from '../../../../packages/core/src/store/store/document-store.ts';
import type { WorkbookOp } from '../../../../packages/core/src/store/store/ops.ts';
import type { OwnerCase } from './cases.ts';
import {
  LIST_FILTER_BOOK,
  LIST_FILTER_OP_BOOK,
  LIST_FILTER_OP_SHEET,
  LIST_FILTER_PROBLEM,
  LIST_ROWS_BOOK,
  LIST_ROWS_SHEET,
  LIST_SHEET_BOOK,
  LIST_SHEET_CELLS,
  MOVED,
  OWNER,
  SORT_BOOK,
  SORT_KEYS,
  SORT_MOVE,
  SORT_SCAN,
} from './sites.ts';

const SORT = {
  op: 'sortWorksheetFilter',
  sheet: 'Bank',
  keys: [{ colId: 3 }],
  confirm: 'move-hidden-rows',
} as const satisfies WorkbookOp;
/** Without the confirmation. */
const UNASKED = { op: SORT.op, sheet: 'Bank', keys: SORT.keys } as const satisfies WorkbookOp;
const DOWN = { ...SORT, keys: [{ colId: 3, descending: true }] } as const satisfies WorkbookOp;

const SHEETS = [LIST_SHEET_BOOK, LIST_SHEET_CELLS];
const GUARD = [
  LIST_FILTER_OP_BOOK,
  LIST_FILTER_BOOK,
  LIST_FILTER_OP_SHEET,
  LIST_FILTER_PROBLEM,
  ...SHEETS,
];
const READER = [LIST_ROWS_BOOK, LIST_ROWS_SHEET, ...SHEETS];
const KEYS = [...GUARD, SORT_BOOK, SORT_KEYS];
const SCANNED = [...KEYS, SORT_SCAN];
const MOVING = [...SCANNED, SORT_MOVE, MOVED];

interface Trial {
  /** The filter range names every row of the grid. */
  readonly grid?: boolean;
  /** The content of the filter. */
  readonly filter?: string;
  /** The formula of the other sheet. */
  readonly outside?: string;
  /** A consolidation on the other sheet reads this range of the list (x:dataRef, 18.3.1.30). */
  readonly consolidate?: string;
  /** Row 5 is in the sheet twice. */
  readonly duplicate?: boolean;
  /** Row 4 has a height of 0 in place of its hidden flag. */
  readonly flat?: boolean;
  /** The amount of row 4 is the result of a formula. */
  readonly staleKey?: boolean;
}

const CRITERION =
  '<filterColumn colId="2"><filters><filter val="INV-1005"/></filters></filterColumn>';
const STATE = '<sortState ref="A2:D5"><sortCondition ref="B2:B5"/></sortState>';

/** Four payments. The third is hidden in the file. */
function book(o: Trial = {}): FixtureWorkbook {
  const payments = [1500, 374.94, 1000, 810].map((amount, i) => {
    const r = i + 2;
    return row(
      r,
      [
        c(`A${r}`, 46356),
        c(`B${r}`, `PAY-31${i}`),
        c(`C${r}`, `INV-100${[1, 3, 4, 5][i]}`),
        c(`D${r}`, amount, o.staleKey && r === 4 ? { f: '500*2' } : {}),
      ],
      r !== 4 ? '' : o.flat ? 'ht="0" customHeight="1"' : 'hidden="1"'
    );
  });
  return {
    sheets: [
      {
        name: 'Bank',
        rows:
          row(1, [c('A1', 'Paid on'), c('B1', 'Payment'), c('C1', 'Invoice'), c('D1', 'Amount')]) +
          payments.join('') +
          (o.duplicate ? row(5, [c('A5', 1)]) : ''),
        beforeMerges: `<autoFilter ref="A1:D${o.grid ? 1048576 : 5}">${o.filter ?? ''}</autoFilter>`,
      },
      {
        name: 'Total',
        rows: row(1, [c('A1', 3684.94, { f: o.outside ?? 'SUM(Bank!D:D)' })]),
        ...(o.consolidate
          ? {
              beforeMerges: `<dataConsolidate><dataRefs count="1"><dataRef ref="${o.consolidate}" sheet="Bank"/></dataRefs></dataConsolidate>`,
            }
          : {}),
      },
    ],
  };
}

const sort =
  (op: WorkbookOp, fault?: 'split'): OwnerCase['run'] =>
  ([pkg], call) => {
    const store = new WorkbookDocumentStore(pkg!);
    const result = call('transact', (ops: readonly WorkbookOp[]) => store.transact(ops))([op]);
    if (!result.ok) {
      const { code, subject, about } = result.rejection;
      const unchanged = store.package === pkg && store.revision === 0 && !store.canUndo;
      return { refused: code, subject, about: about?.kind ?? null, unchanged };
    }
    const root = xmlPartOf(store.package, '/xl/worksheets/sheet1.xml')!.root;
    const rows = children(child(root, 'x:sheetData'), 'x:row')
      .slice(1)
      .map((r) => {
        const cells = children(r, 'x:c');
        return [
          attr(r, 'r'),
          textOf(cells[1]).trim(),
          textOf(child(cells[3], 'x:v')),
          attr(r, 'hidden') ?? '',
        ];
      });
    // Fault on the small fixture only: the first two payments exchange their amounts.
    if (fault === 'split') [rows[0]![2], rows[1]![2]] = [rows[1]![2]!, rows[0]![2]!];
    return {
      committed: result.revision,
      rows,
      state: path(root, 'x:autoFilter', 'x:sortState') !== undefined,
    };
  };

/** The hidden records that a dialog names before it asks for the confirmation. */
const readHidden: OwnerCase['run'] = ([pkg], call) => {
  const store = new WorkbookDocumentStore(pkg!);
  const r = call('worksheetRowVisibility', (request: { sheet: string }) =>
    store.worksheetRowVisibility(request)
  )({ sheet: 'Bank' });
  if (!r.ok) return { refused: r.rejection.code, subject: r.rejection.subject };
  const { records, total, criteria, sortState, rows } = r.value;
  return { records, total, criteria, sortState, rows: rows.map((x) => [x.row, x.reason]) };
};

const P0 = ['PAY-310', '1500', ''];
const P1 = ['PAY-311', '374.94', ''];
const P2 = ['PAY-312', '1000', '1'];
const P3 = ['PAY-313', '810', ''];
const ordered = (...records: readonly string[][]) => ({
  committed: 1,
  rows: records.map((r, i) => [String(i + 2), ...r]),
  state: false,
});

const MOVE_WORK = {
  appliedOps: 1,
  refusedOps: 0,
  sortRecords: 4,
  sortKeyCells: 4,
  sortReferenceTexts: 1,
  sortRowsMoved: 3,
  filterRows: 0,
  touchedPartChecks: 1,
};
const REFUSED = { ...MOVE_WORK, appliedOps: 0, refusedOps: 1, touchedPartChecks: 0 };
const NO_KEYS = {
  ...REFUSED,
  sortRecords: 0,
  sortKeyCells: 0,
  sortReferenceTexts: 0,
  sortRowsMoved: 0,
};

const make = (
  name: string,
  ids: readonly string[],
  trial: Trial,
  op: WorkbookOp,
  result: unknown,
  work: Readonly<Record<string, number>>
): OwnerCase => ({
  check: `${OWNER}.list-sort.${name}`,
  ids,
  books: [book(trial)],
  expected: { result, work },
  run: sort(op),
});
const refused = (code: string, subject: string, about: string | null) => ({
  refused: code,
  subject,
  about,
  unchanged: true,
});

const HIDDEN = { total: 1, criteria: false, sortState: false, rows: [[3, 'stored']] };
const reader = (
  name: string,
  trial: Trial,
  result: unknown,
  work: Readonly<Record<string, number>>
): OwnerCase => ({
  check: `${OWNER}.list-sort.${name}`,
  ids: READER,
  books: [book(trial)],
  expected: { result, work: { ...work, sheetIndexBuilds: 1, appliedOps: 0, refusedOps: 0 } },
  run: readHidden,
});

export const LIST_SORT_CASES: readonly OwnerCase[] = [
  make('up', MOVING, {}, SORT, ordered(P1, P3, P2, P0), MOVE_WORK),
  make('grid', MOVING, { grid: true }, SORT, ordered(P1, P3, P2, P0), MOVE_WORK),
  make('down', MOVING, {}, DOWN, ordered(P0, P2, P3, P1), MOVE_WORK),
  make(
    'outside',
    SCANNED,
    { outside: 'Bank!D5' },
    SORT,
    refused('table-reference', 'Total!A1', 'cell'),
    { ...REFUSED, sortRowsMoved: 0 }
  ),
  make('stale-key', KEYS, { staleKey: true }, SORT, refused('table-unverified', 'Bank!D4', null), {
    ...NO_KEYS,
    sortRecords: 3,
    sortKeyCells: 3,
  }),
  // The criteria are the last reason, after every read of a sort that applies.
  make(
    'filtered',
    MOVING,
    { filter: CRITERION },
    SORT,
    refused('table-unverified', 'Bank!A1:D5', 'filter'),
    REFUSED
  ),
  make(
    'stored-state',
    GUARD,
    { filter: STATE },
    SORT,
    refused('table-unverified', 'Bank!A1:D5', 'filter'),
    NO_KEYS
  ),
  // The question about the hidden record comes when the sort could apply.
  make(
    'hidden',
    MOVING,
    {},
    UNASKED,
    refused('table-destructive', 'Bank!A1:D5', 'filter'),
    REFUSED
  ),
  make(
    'flat',
    MOVING,
    { flat: true },
    UNASKED,
    refused('table-destructive', 'Bank!A1:D5', 'filter'),
    REFUSED
  ),
  make(
    'consolidated',
    SCANNED,
    { consolidate: 'A1:D5' },
    SORT,
    refused('table-reference', 'Total: dataRef', 'sheet-content'),
    { ...REFUSED, sortRowsMoved: 0 }
  ),
  make(
    'consolidated-beside',
    MOVING,
    { consolidate: 'F1:G5' },
    SORT,
    ordered(P1, P3, P2, P0),
    MOVE_WORK
  ),
  reader('rows', {}, { records: 4, ...HIDDEN }, { visibilityRows: 4 }),
  reader('rows-grid', { grid: true }, { records: 1048575, ...HIDDEN }, { visibilityRows: 4 }),
  reader(
    'rows-flat',
    { flat: true },
    { records: 4, ...HIDDEN, rows: [[3, 'height']] },
    { visibilityRows: 4 }
  ),
  reader(
    'rows-duplicate',
    { duplicate: true },
    { refused: 'invalid-sheet', subject: 'Bank' },
    { visibilityRows: 0 }
  ),
];

const variant = (name: string, change: Partial<OwnerCase>): OwnerCase => ({
  ...LIST_SORT_CASES.find((k) => k.check === `${OWNER}.list-sort.${name}`)!,
  ...change,
});

/** Each control changes one input or result, and its check must observe another outcome. */
export const LIST_SORT_FAULTS: readonly (readonly [string, () => OwnerCase])[] = [
  ['list-sort-split-record', () => variant('up', { run: sort(SORT, 'split') })],
  ['list-sort-direction', () => variant('down', { run: sort(SORT) })],
  ['list-sort-short-range', () => variant('grid', { books: [book({ filter: CRITERION })] })],
  ['list-sort-total-only', () => variant('outside', { books: [book()] })],
  ['list-sort-stored-key', () => variant('stale-key', { books: [book()] })],
  ['list-sort-no-criterion', () => variant('filtered', { books: [book()] })],
  ['list-sort-confirmed', () => variant('hidden', { run: sort(SORT) })],
  ['list-sort-flat-confirmed', () => variant('flat', { run: sort(SORT) })],
  ['list-sort-flat-hidden', () => variant('rows-flat', { books: [book()] })],
  ['list-sort-no-source', () => variant('consolidated', { books: [book()] })],
  [
    'list-sort-source-moved',
    () => variant('consolidated-beside', { books: [book({ consolidate: 'D2:D3' })] }),
  ],
  ['list-sort-rows-other', () => variant('rows', { books: [book({ filter: STATE })] })],
  ['list-sort-rows-once', () => variant('rows-duplicate', { books: [book()] })],
  ['list-sort-no-state', () => variant('stored-state', { books: [book()] })],
];
