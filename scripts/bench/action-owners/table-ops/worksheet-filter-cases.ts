// The table.filter work check of the worksheet filter (change `workbook-table-editing`, task 2.3).
// The sheet `Bank` is a made-up list of payments with the filter of the worksheet
// (x:autoFilter, CT_AutoFilter, ECMA-376 Part 1, 18.3.1.2) and no table. The invoice column is
// offset 2 of the range (x:filterColumn/@colId, CT_FilterColumn, 18.3.2.7).
//
// A range can name every row of the grid. The work must follow the four stored rows (x:row,
// CT_Row, 18.3.1.73). A row hidden in the file stays hidden after a clear, as its reason is unknown.
//
// The filter flag of the file (x:sheetPr/@filterMode, CT_SheetPr, 18.3.1.82) goes with the last
// criterion, unless a built-in name of this sheet shows an advanced filter. A name gives its sheet
// by position (x:definedName/@localSheetId, CT_DefinedName, 18.2.5).

import { c, row, type FixtureWorkbook } from '../../../fixtures/builder.ts';
import {
  xmlPartOf,
  type XlsxPackage,
} from '../../../../packages/core/src/store/package/package.ts';
import { attr, child, children } from '../../../../packages/core/src/store/package/query.ts';
import { WorkbookDocumentStore } from '../../../../packages/core/src/store/store/document-store.ts';
import type { WorkbookOp } from '../../../../packages/core/src/store/store/ops.ts';
import type { OwnerCase } from './cases.ts';
import {
  FILTER_FLAG,
  LIST_FILTER_BOOK,
  LIST_FILTER_CHANGES,
  LIST_FILTER_OP_BOOK,
  LIST_FILTER_OP_SHEET,
  LIST_FILTER_PROBLEM,
  LIST_FILTER_ROWS,
  LIST_ITEMS_BOOK,
  LIST_ITEMS_SHEET,
  LIST_SHEET_BOOK,
  LIST_SHEET_CELLS,
  OWNER,
} from './sites.ts';

const SHEET = { sheet: 'Bank' } as const;
const SET = {
  op: 'setWorksheetFilter',
  ...SHEET,
  colId: 2,
  values: ['INV-1001', 'INV-1005'],
  blank: true,
} as const;
const AMOUNT = { ...SET, colId: 3 } as const;
const CLEAR = { op: 'clearWorksheetFilter', ...SHEET } as const;

const GUARD = [
  LIST_FILTER_OP_BOOK,
  LIST_FILTER_BOOK,
  LIST_FILTER_OP_SHEET,
  LIST_FILTER_PROBLEM,
  LIST_SHEET_BOOK,
  LIST_SHEET_CELLS,
];
const ALL = [...GUARD, LIST_FILTER_ROWS, LIST_FILTER_CHANGES];

interface Trial {
  /** The filter range names every row of the grid. */
  readonly grid?: boolean;
  /** The file holds the criterion and the hidden rows 3 and 4. */
  readonly stored?: boolean;
  /** Two rows have the number 4. */
  readonly duplicate?: boolean;
  /** `Bank` comes second, and the criteria name of an advanced filter is on the sheet here. */
  readonly advanced?: 'Notes' | 'Bank';
}

function book(o: Trial = {}): FixtureWorkbook {
  const payments = [1500, 374.94, 1000, 810].map((amount, i) => {
    const r = i + 2;
    return row(
      r,
      [
        c(`A${r}`, 46356),
        c(`B${r}`, `PAY-31${i}`),
        c(`C${r}`, `INV-100${[1, 3, 4, 5][i]}`),
        c(`D${r}`, amount),
      ],
      o.stored && (r === 3 || r === 4) ? 'hidden="1"' : ''
    );
  });
  const criterion =
    '<filterColumn colId="2"><filters blank="1"><filter val="INV-1001"/><filter val="INV-1005"/></filters></filterColumn>';
  return {
    ...(o.advanced
      ? {
          definedNames: `<definedName name="_xlnm.Criteria" localSheetId="${o.advanced === 'Bank' ? 1 : 0}">${o.advanced}!$F$1:$F$2</definedName>`,
        }
      : {}),
    sheets: [
      ...(o.advanced ? [{ name: 'Notes', rows: row(1, [c('F1', 'Payment')]) }] : []),
      {
        name: 'Bank',
        rows:
          row(1, [c('A1', 'Paid on'), c('B1', 'Payment'), c('C1', 'Invoice'), c('D1', 'Amount')]) +
          payments.join('') +
          (o.duplicate ? row(4, [c('A4', 1)]) : ''),
        beforeMerges: `<autoFilter ref="A1:D${o.grid ? 1048576 : 5}">${o.stored ? criterion : ''}</autoFilter>`,
      },
    ],
  };
}

/** The worksheet part with the filter: `Bank` is the first or the second sheet. */
const bank = (pkg: XlsxPackage) =>
  [1, 2]
    .map((n) => xmlPartOf(pkg, `/xl/worksheets/sheet${n}.xml`)?.root)
    .find((root) => child(root, 'x:autoFilter'))!;

const edit =
  (ops: readonly WorkbookOp[], fault?: 'reveal'): OwnerCase['run'] =>
  ([pkg], call) => {
    const store = new WorkbookDocumentStore(pkg!);
    for (const op of ops) {
      const before = store.package;
      const result = call('transact', (list: readonly WorkbookOp[]) => store.transact(list))([op]);
      if (!result.ok)
        return {
          refused: result.rejection.code,
          subject: result.rejection.subject,
          unchanged: store.package === before,
        };
    }
    const root = bank(store.package);
    const hidden = children(child(root, 'x:sheetData'), 'x:row')
      .filter((r) => attr(r, 'hidden') === '1')
      .map((r) => Number(attr(r, 'r')));
    return {
      committed: store.revision,
      criteria: children(child(root, 'x:autoFilter'), 'x:filterColumn').map((f) =>
        attr(f, 'colId')
      ),
      hidden: fault === 'reveal' ? [] : hidden,
      active: attr(child(root, 'x:sheetPr'), 'filterMode') === '1',
    };
  };

/** The clear in a new store, after another store set the filter. The flag is then of the file. */
const reopened: OwnerCase['run'] = ([pkg], call, mark) => {
  const store = new WorkbookDocumentStore(pkg!);
  const set = call('transact', (list: readonly WorkbookOp[]) => store.transact(list))([SET]);
  if (!set.ok) return { refused: set.rejection.code };
  const flag = attr(child(bank(store.package), 'x:sheetPr'), 'filterMode') === '1';
  return { flag, after: edit([CLEAR])([store.package], call, mark) };
};

const make = (
  name: string,
  ids: readonly string[],
  trial: Trial,
  ops: readonly WorkbookOp[],
  result: unknown,
  work: Readonly<Record<string, number>>
): OwnerCase => ({
  check: `${OWNER}.list-filter.${name}`,
  ids,
  books: [book(trial)],
  expected: { result, work },
  run: edit(ops),
});

const filtered = { committed: 1, criteria: ['2'], hidden: [3, 4], active: true };
const SET_WORK = {
  appliedOps: 1,
  refusedOps: 0,
  filterRows: 4,
  filterKeyCells: 4,
  filterRowsChanged: 2,
  filterOutputRows: 0,
  touchedPartChecks: 1,
};

/** The rows that the file hides stay. `active` says whether the flag of the file stays. */
const flagCase = (name: string, advanced: 'Notes' | 'Bank', active: boolean): OwnerCase => ({
  ...make(
    name,
    [...ALL, FILTER_FLAG],
    { advanced },
    [],
    { flag: true, after: { committed: 1, criteria: [], hidden: [3, 4], active } },
    { ...SET_WORK, appliedOps: 2, filterRows: 8, touchedPartChecks: 2 }
  ),
  run: reopened,
});

/** The values of the invoice column, one text for each page, with the counts of the blanks. */
const readItems: OwnerCase['run'] = ([pkg], call) => {
  const store = new WorkbookDocumentStore(pkg!);
  const page = (offset: number) => {
    const r = call(
      'worksheetFilterItems',
      (request: { sheet: string; colId: number; offset: number; limit: number }) =>
        store.worksheetFilterItems(request)
    )({ ...SHEET, colId: 2, offset, limit: 1 });
    if (!r.ok) return { refused: r.rejection.code, subject: r.rejection.subject };
    const { criterion, total, items, blank } = r.value;
    return { criterion, total, items: items.map((i) => [i.text, i.shown, i.available]), blank };
  };
  return [page(0), page(1)];
};
const items = (
  name: string,
  trial: Trial,
  result: unknown,
  work: Readonly<Record<string, number>>
): OwnerCase => ({
  check: `${OWNER}.list-filter.${name}`,
  ids: [LIST_ITEMS_BOOK, LIST_ITEMS_SHEET, LIST_SHEET_BOOK, LIST_SHEET_CELLS],
  books: [book(trial)],
  expected: { result, work: { ...work, sheetIndexBuilds: 1, appliedOps: 0, refusedOps: 0 } },
  run: readItems,
});
const pagesOf = (criterion: string, second: readonly unknown[], blank: unknown) => {
  const page = (item: readonly unknown[]) => ({ criterion, total: 4, items: [item], blank });
  return [page(['INV-1001', true, 1]), page(second)];
};
const ITEMS_WORK = { filterSummaryBuilds: 1, filterSummaryHits: 1, filterItemCells: 4 };

export const LIST_FILTER_CASES: readonly OwnerCase[] = [
  make('set', ALL, {}, [SET], filtered, SET_WORK),
  make('grid', ALL, { grid: true }, [SET], filtered, SET_WORK),
  make(
    'clear',
    ALL,
    {},
    [SET, CLEAR],
    { committed: 2, criteria: [], hidden: [], active: false },
    { ...SET_WORK, appliedOps: 2, filterRows: 8, filterRowsChanged: 4, touchedPartChecks: 2 }
  ),
  make(
    'clear-stored',
    ALL,
    { stored: true },
    [CLEAR],
    { committed: 1, criteria: [], hidden: [3, 4], active: false },
    { ...SET_WORK, filterKeyCells: 0, filterRowsChanged: 0 }
  ),
  // The name of the first sheet says nothing about `Bank`. Its own name keeps the flag.
  flagCase('flag', 'Notes', false),
  flagCase('flag-advanced', 'Bank', true),
  make(
    'number',
    ALL,
    {},
    [AMOUNT],
    { refused: 'table-unverified', subject: 'Bank!D2', unchanged: true },
    {
      appliedOps: 0,
      refusedOps: 1,
      filterRows: 1,
      filterKeyCells: 1,
      filterRowsChanged: 0,
      touchedPartChecks: 0,
    }
  ),
  make(
    'duplicate',
    GUARD,
    { duplicate: true },
    [SET],
    { refused: 'invalid-sheet', subject: 'Bank', unchanged: true },
    { appliedOps: 0, refusedOps: 1, filterRows: 0, filterKeyCells: 0, touchedPartChecks: 0 }
  ),
  items(
    'items',
    {},
    pagesOf('none', ['INV-1003', true, 1], { count: 0, shown: true, available: 0 }),
    ITEMS_WORK
  ),
  items(
    'items-grid',
    { grid: true },
    pagesOf('none', ['INV-1003', true, 1], { count: 1048571, shown: true, available: 1048571 }),
    ITEMS_WORK
  ),
  // The file hides the record of the second value, so no filter can show it.
  items(
    'items-stored',
    { stored: true },
    pagesOf('values', ['INV-1003', false, 0], { count: 0, shown: true, available: 0 }),
    ITEMS_WORK
  ),
  items(
    'items-duplicate',
    { duplicate: true },
    [
      { refused: 'invalid-sheet', subject: 'Bank' },
      { refused: 'invalid-sheet', subject: 'Bank' },
    ],
    { filterSummaryBuilds: 0, filterSummaryHits: 0, filterItemCells: 0 }
  ),
];

const variant = (name: string, change: Partial<OwnerCase>): OwnerCase => ({
  ...LIST_FILTER_CASES.find((k) => k.check === `${OWNER}.list-filter.${name}`)!,
  ...change,
});

/** Each control changes one input or result, and its check must observe another outcome. */
export const LIST_FILTER_FAULTS: readonly (readonly [string, () => OwnerCase])[] = [
  ['list-filter-other-value', () => variant('set', { run: edit([{ ...SET, values: ['x'] }]) })],
  ['list-filter-no-clear', () => variant('clear', { run: edit([SET]) })],
  ['list-filter-reveal-stored', () => variant('clear-stored', { run: edit([CLEAR], 'reveal') })],
  ['list-filter-flag-own-name', () => variant('flag', { books: [book({ advanced: 'Bank' })] })],
  [
    'list-filter-flag-other-name',
    () => variant('flag-advanced', { books: [book({ advanced: 'Notes' })] }),
  ],
  ['list-filter-text-column', () => variant('number', { run: edit([SET]) })],
  ['list-filter-items-stored', () => variant('items-stored', { books: [book()] })],
  ['list-filter-items-short', () => variant('items-grid', { books: [book()] })],
  ['list-filter-items-once', () => variant('items-duplicate', { books: [book()] })],
  ['list-filter-row-once', () => variant('duplicate', { books: [book()] })],
];
