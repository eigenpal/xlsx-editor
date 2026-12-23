// The table.filter work check for workbook-table-editing, task 2.3.
// The table starts at B1 (x:table, CT_Table, ECMA-376 Part 1, 18.5.1.2).
// The color column has id 13 (x:tableColumn, CT_TableColumn, 18.5.1.3).
// The filter stores its offset 1 (x:autoFilter, CT_AutoFilter, 18.3.1.2
// and x:filterColumn, CT_FilterColumn, 18.3.2.7). The values and blank
// flag use x:filter and x:filters (CT_Filter, 18.3.2.6 and CT_Filters, 18.3.2.8).
//
// Row 4 already has x:row/@hidden (CT_Row, 18.3.1.73). Only the store
// that hid rows 3 and 6 can show them again. A new store sees the same
// flags with no proof of their owner. These cases check both stores.

import { NS_R, NS_X, c, row, type FixtureWorkbook } from '../../../fixtures/builder.ts';
import { TABLE_CONTENT_TYPE } from '../../../fixtures/table-cases.ts';
import { tablePreview } from '../../../../packages/core/src/cascade/table-preview.ts';
import {
  xmlPartOf,
  type XlsxPackage,
} from '../../../../packages/core/src/store/package/package.ts';
import { attr, child, children } from '../../../../packages/core/src/store/package/query.ts';
import { WorkbookDocumentStore } from '../../../../packages/core/src/store/store/document-store.ts';
import type { WorkbookOp } from '../../../../packages/core/src/store/store/ops.ts';
import type { Call, OwnerCase } from './cases.ts';
import {
  FILTER_APPLY_BOOK,
  FILTER_APPLY_GUARD,
  FILTER_APPLY_SHEET,
  FILTER_CHANGES,
  FILTER_GROW,
  FILTER_GUARD,
  FILTER_READ_BOOK,
  FILTER_READ_GUARD,
  FILTER_READ_SHEET,
  FILTER_REMOVE,
  ITEMS_BOOK,
  ITEMS_SHEET,
  OWNER,
  SUMMARY_BOOK,
  SUMMARY_SHEET,
  VISIBILITY_BOOK,
  VISIBILITY_SHEET,
} from './sites.ts';

const TARGET = { sheet: 'Data', table: 'Batch' };
const COLOR = { ...TARGET, column: 13 };
const SET = { op: 'setTableFilter', ...COLOR, values: ['RED', 'red'], blank: true } as const;
const EXCLUDE_BLANK = { ...SET, blank: false } as const;
const CONVERT = { op: 'convertTableToRange', ...TARGET } as const;
const DELETE = { op: 'deleteTable', ...TARGET, confirm: 'delete-values' } as const;
const CLEAR = { op: 'clearTableFilter', ...COLOR } as const;
const REAPPLY = { op: 'reapplyTableFilter', ...TARGET } as const;
const EDIT = {
  op: 'setCellValue',
  sheet: 'Data',
  ref: 'C3',
  value: { type: 'string', value: 'Red' },
} as const;
const GROW = { op: 'appendTableRows', ...TARGET, count: 1 } as const;
const SHRINK = { op: 'resizeTable', ...TARGET, ref: 'B1:D4' } as const;

const APPLY = [
  FILTER_GUARD,
  FILTER_APPLY_GUARD,
  FILTER_APPLY_SHEET,
  FILTER_APPLY_BOOK,
  FILTER_CHANGES,
];
const READER_GUARD = [FILTER_GUARD, FILTER_READ_GUARD];
const READ = [...READER_GUARD, FILTER_READ_BOOK, FILTER_READ_SHEET];
const ITEMS_GUARD = [...READER_GUARD, SUMMARY_SHEET, ITEMS_SHEET];
const ITEMS = [...READ, SUMMARY_SHEET, SUMMARY_BOOK, ITEMS_SHEET, ITEMS_BOOK];
const VISIBILITY = [...READ, VISIBILITY_SHEET, VISIBILITY_BOOK];
const BOTH = [...new Set([...APPLY, ...VISIBILITY])];

interface Trial {
  readonly last?: 6 | 8 | 100001;
  readonly filtered?: boolean;
  readonly stale?: boolean;
  readonly numeric?: boolean;
  readonly duplicate?: 'Data' | 'Other';
  readonly zone?: boolean;
}

const criterion =
  '<filterColumn colId="1"><filters blank="1"><filter val="RED"/></filters></filterColumn>';
const zoneCriterion =
  '<filterColumn colId="2"><filters><filter val="Ship"/></filters></filterColumn>';

function book(o: Trial = {}): FixtureWorkbook {
  const ref = `B1:D${o.last ?? 6}`;
  const table =
    `<table xmlns="${NS_X}" id="1" name="Batch" displayName="Batch" ref="${ref}">` +
    `<autoFilter ref="${ref}">${o.filtered ? criterion : ''}${o.zone ? zoneCriterion : ''}</autoFilter>` +
    '<tableColumns count="3"><tableColumn id="7" name="Id"/><tableColumn id="13" name="Color"/>' +
    '<tableColumn id="29" name="Zone"/></tableColumns></table>';
  const hidden = 'hidden="1"';
  const excluded = o.filtered ? hidden : '';
  const duplicate = row(9, [c('B9', 7), c('B9', 8)]);
  const rows =
    row(1, [c('B1', 'Id'), c('C1', 'Color'), c('D1', 'Zone')]) +
    row(2, [c('B2', 11), c('C2', 0, { t: 's' }), c('D2', o.zone ? 9 : 'Hold')]) +
    row(3, [c('B3', 12), c('C3', o.numeric ? 12 : 'Blue'), c('D3', 'Ship')], excluded) +
    row(4, [c('B4', 13), c('C4', 'red'), c('D4', 'Hold')], hidden) +
    row(5, [c('B5', 14), c('D5', 'Hold')]) +
    row(
      6,
      [
        c('B6', 15),
        o.stale ? c('C6', 'Amber', { t: 'str', f: '"Amber"' }) : c('C6', 'Amber'),
        c('D6', 'Ship'),
      ],
      excluded
    ) +
    (o.duplicate === 'Data' ? duplicate : '');
  return {
    strings: ['Red'],
    sheets: [
      {
        name: 'Data',
        rows,
        afterPageSetup: '<tableParts count="1"><tablePart r:id="rIdT1"/></tableParts>',
        rels: [['rIdT1', `${NS_R}/table`, '../tables/table1.xml']],
      },
      { name: 'Other', rows: row(1, [c('A1', 9)]) + (o.duplicate === 'Other' ? duplicate : '') },
    ],
    extraParts: [['xl/tables/table1.xml', TABLE_CONTENT_TYPE, new TextEncoder().encode(table)]],
  };
}

function stored(pkg: XlsxPackage) {
  const sheet = xmlPartOf(pkg, '/xl/worksheets/sheet1.xml')!.root;
  const table = xmlPartOf(pkg, '/xl/tables/table1.xml')?.root;
  const filter = child(table, 'x:autoFilter');
  const columns = children(filter, 'x:filterColumn').map((column) => {
    const criteria = child(column, 'x:filters');
    return [
      attr(column, 'colId'),
      attr(criteria, 'blank'),
      children(criteria, 'x:filter').map((item) => attr(item, 'val')),
    ];
  });
  const hidden = children(child(sheet, 'x:sheetData'), 'x:row')
    .filter((r) => attr(r, 'hidden') === '1')
    .map((r) => Number(attr(r, 'r')));
  // x:sheetPr/@filterMode (CT_SheetPr, ECMA-376 Part 1, 18.3.1.82).
  const active = attr(child(sheet, 'x:sheetPr'), 'filterMode') === '1';
  return { ref: attr(filter, 'ref'), columns, hidden, active };
}

const visibility = (store: WorkbookDocumentStore, call: Call) => {
  const read = call('tableRowVisibility', (request: typeof TARGET) =>
    store.tableRowVisibility(request)
  )(TARGET);
  if (!read.ok) return { refused: read.rejection.code, subject: read.rejection.subject };
  const { criteria, evaluates, total, rows } = read.value;
  return {
    criteria,
    evaluates,
    total,
    rows: rows.map(({ row, reason, failing, undecided }) => [
      row + 1,
      reason.kind,
      reason.kind === 'filter' ? reason.table : null,
      failing,
      undecided,
    ]),
  };
};

type OpFault = 'forget' | 'rescan' | 'reveal';

const edit =
  (ops: readonly WorkbookOp[], inspect: boolean, fault?: OpFault): OwnerCase['run'] =>
  ([pkg], call, mark) => {
    const store = new WorkbookDocumentStore(pkg!);
    const apply = call('transact', (list: readonly WorkbookOp[]) => store.transact(list));
    for (const op of ops) {
      const before = store.package;
      const revision = store.revision;
      const result = apply([op]);
      if (!result.ok)
        return {
          refused: result.rejection.code,
          subject: result.rejection.subject,
          unchanged: store.package === before && store.revision === revision,
        };
    }
    const after = store.package;
    const paint = () => {
      if (fault === 'rescan')
        call('tablePreview', tablePreview)(mark(after, 'filtered'), 'Data', [1, 1, 5, 3]);
    };
    paint();
    const snapshot = stored(after);
    // The bad result shows stored rows 3 and 6.
    if (fault === 'reveal') snapshot.hidden = snapshot.hidden.filter((n) => n === 4);
    return {
      committed: store.revision,
      tables: [snapshot],
      ...(inspect
        ? {
            visibility: visibility(
              fault === 'forget' ? new WorkbookDocumentStore(after) : store,
              call
            ),
          }
        : {}),
    };
  };

interface Request {
  readonly column: number;
  readonly offset?: number;
  readonly limit?: number;
}
const page = (store: WorkbookDocumentStore, call: Call, q: Request) => {
  const read = call('tableFilterItems', (request: typeof TARGET & Request) =>
    store.tableFilterItems(request)
  )({ ...TARGET, ...q });
  if (!read.ok) return { refused: read.rejection.code, subject: read.rejection.subject };
  const { criterion, offset, records, total, items, blank, other, stale } = read.value;
  return {
    criterion,
    offset,
    records,
    total,
    items: items.map((i) => [i.text, i.count, i.shown]),
    blank,
    other,
    stale,
  };
};

const items =
  (request: Request): OwnerCase['run'] =>
  ([pkg], call) =>
    page(new WorkbookDocumentStore(pkg!), call, request);

type PageFault = 'rebuild' | 'stale';

// A second page can reuse a summary. A different column or revision cannot.
const pages =
  (change: 'column' | 'edit', fault?: PageFault): OwnerCase['run'] =>
  ([pkg], call) => {
    const store = new WorkbookDocumentStore(pkg!);
    const first = page(store, call, PAGE);
    const next = page(fault === 'rebuild' ? new WorkbookDocumentStore(pkg!) : store, call, {
      ...PAGE,
      offset: 2,
    });
    const invalid = page(store, call, { ...PAGE, limit: 1001 });
    if (change === 'edit') {
      const result = call('transact', (ops: readonly WorkbookOp[]) => store.transact(ops))([EDIT]);
      if (!result.ok) return { refused: result.rejection.code };
    }
    const current = page(store, call, change === 'edit' ? PAGE : { ...PAGE, column: 29 });
    return { first, next, invalid, current: fault === 'stale' ? first : current };
  };

const make = (
  name: string,
  ids: readonly string[],
  trial: Trial,
  run: OwnerCase['run'],
  result: unknown,
  work: Readonly<Record<string, number>>
): OwnerCase => ({
  check: `${OWNER}.filter.${name}`,
  ids,
  books: [book(trial)],
  expected: { result, work },
  run,
});

const filtered = (last = 6) => ({
  committed: 1,
  tables: [{ ref: `B1:D${last}`, columns: [['1', '1', ['RED']]], hidden: [3, 4, 6], active: true }],
  visibility: {
    criteria: true,
    evaluates: true,
    total: 3,
    rows: [
      [3, 'filter', 'Batch', [13], []],
      [4, 'stored', null, [], []],
      [6, 'filter', 'Batch', [13], []],
    ],
  },
});
const cleared = (committed: number, hidden: number[]) => ({
  committed,
  tables: [{ ref: 'B1:D6', columns: [], hidden, active: false }],
  visibility: {
    criteria: false,
    evaluates: true,
    total: hidden.length,
    rows: hidden.map((r) => [r, 'stored', null, [], []]),
  },
});
const refused = (subject: string) => ({ refused: 'table-unverified', subject, unchanged: true });
const SET_WORK = {
  appliedOps: 1,
  refusedOps: 0,
  filterRows: 5,
  filterKeyCells: 5,
  filterRowsChanged: 2,
  visibilityRows: 5,
  filterItemCells: 0,
  filterOutputRows: 0,
  filterSummaryBuilds: 0,
  tablePartParses: 1,
  touchedPartChecks: 1,
  'table.cellLookups': 0,
  'table.rowLookups': 0,
};
const STOP = {
  appliedOps: 0,
  refusedOps: 1,
  filterRows: 5,
  filterKeyCells: 5,
  filterRowsChanged: 0,
  touchedPartChecks: 0,
  visibilityRows: 0,
};
const STORED = { filtered: true };
const resized = (last: number) => ({
  committed: 1,
  tables: [
    { ref: `B1:D${last}`, columns: [['1', '1', ['RED']]], hidden: [3, 4, 6], active: false },
  ],
});
const GUARD_WORK = { filterRows: 0, filterKeyCells: 0, filterRowsChanged: 0, sheetIndexBuilds: 1 };
const READ_WORK = {
  filterSummaryBuilds: 1,
  filterSummaryHits: 0,
  filterItemCells: 4,
  visibilityRows: 0,
  sheetIndexBuilds: 1,
  sharedListBuilds: 1,
};
const FIRST = {
  criterion: 'none',
  offset: 0,
  records: 5,
  total: 3,
  items: [
    ['Amber', 1, true],
    ['Blue', 1, true],
  ],
  blank: { count: 1, shown: true },
  other: { count: 0 },
  stale: { count: 0 },
};
const SECOND = { ...FIRST, offset: 2, items: [['Red', 2, true]] };
const PAGE = { column: 13, limit: 2 };
const PAGED = {
  first: FIRST,
  next: SECOND,
  invalid: { refused: 'bad-value', subject: 'Batch' },
};
const PAGED_WORK = {
  ...READ_WORK,
  filterSummaryBuilds: 2,
  filterSummaryHits: 1,
  filterItemCells: 8,
};
// A conversion or a deletion cannot leave rows that this store hid without a
// table. Rows hidden in the file stay hidden, and do not block it.
const REMOVE = [FILTER_REMOVE];
const RANGE = [FILTER_GROW];
const REMOVE_REFUSED = {
  appliedOps: 1,
  refusedOps: 1,
  // The first data row passes the filter. The next row stops the check.
  filterOwnerRows: 2,
  touchedPartChecks: 1,
};
const REMOVED = {
  committed: 1,
  tables: [{ ref: undefined, columns: [], hidden: [3, 4, 6], active: false }],
};
const REMOVED_WORK = {
  ...GUARD_WORK,
  appliedOps: 1,
  refusedOps: 0,
  filterOwnerRows: 5,
  touchedPartChecks: 1,
};
const BAD = { refused: 'invalid-sheet', subject: 'Data' };
const BLOCKED = {
  sheetIndexBuilds: 1,
  filterSummaryBuilds: 0,
  filterItemCells: 0,
  visibilityRows: 0,
};

export const FILTER_CASES: readonly OwnerCase[] = [
  make('set', BOTH, {}, edit([SET], true), filtered(), SET_WORK),
  make('sparse', BOTH, { last: 100001 }, edit([SET], true), filtered(100001), SET_WORK),
  make(
    'hide-blanks',
    APPLY,
    { last: 8 },
    edit([EXCLUDE_BLANK], false),
    {
      committed: 1,
      tables: [
        {
          ref: 'B1:D8',
          columns: [['1', undefined, ['RED']]],
          hidden: [3, 4, 5, 6, 7, 8],
          active: true,
        },
      ],
    },
    {
      ...SET_WORK,
      filterRowsChanged: 5,
      filterOutputRows: 2,
      visibilityRows: 0,
    }
  ),
  make(
    'bounded-output',
    APPLY,
    { last: 100001 },
    edit([EXCLUDE_BLANK], false),
    {
      refused: 'range-too-large',
      subject: 'Batch',
      unchanged: true,
    },
    { ...STOP, filterOutputRows: 0 }
  ),
  make('clear', BOTH, {}, edit([SET, CLEAR], true), cleared(2, [4]), {
    ...SET_WORK,
    appliedOps: 2,
    filterRows: 10,
    filterRowsChanged: 4,
    touchedPartChecks: 2,
  }),
  make('clear-stored', BOTH, STORED, edit([CLEAR], true), cleared(1, [3, 4, 6]), {
    ...SET_WORK,
    filterRowsChanged: 0,
    filterKeyCells: 0,
  }),
  make(
    'reapply',
    BOTH,
    {},
    edit([SET, EDIT, REAPPLY], true),
    {
      committed: 3,
      tables: [{ ref: 'B1:D6', columns: [['1', '1', ['RED']]], hidden: [4, 6], active: true }],
      visibility: {
        criteria: true,
        evaluates: true,
        total: 2,
        rows: [
          [4, 'stored', null, [], []],
          [6, 'filter', 'Batch', [13], []],
        ],
      },
    },
    {
      ...SET_WORK,
      appliedOps: 2,
      filterRows: 10,
      filterKeyCells: 10,
      filterRowsChanged: 3,
      touchedPartChecks: 3,
    }
  ),
  make('stale', APPLY, { stale: true }, edit([SET], false), refused('Data!C6'), STOP),
  make(
    'reapply-stale',
    APPLY,
    { ...STORED, stale: true },
    edit([REAPPLY], false),
    refused('Data!C6'),
    STOP
  ),
  make(
    'excluded-undecided',
    APPLY,
    { zone: true },
    edit([{ ...SET, values: ['Blue'] }], false),
    refused('Data!D2'),
    {
      ...STOP,
      filterRows: 1,
      filterKeyCells: 2,
    }
  ),
  make(
    'clear-undecided',
    APPLY,
    { ...STORED, zone: true },
    edit([CLEAR], false),
    refused('Data!D2'),
    {
      ...STOP,
      filterRows: 1,
      filterKeyCells: 1,
    }
  ),
  // A row that this store hid cannot leave the table, and the table cannot
  // grow past the filter limit. The saved criteria alone stop neither.
  make(
    'append-filtered',
    RANGE,
    { last: 100001 },
    edit([SET, GROW], false),
    { ...refused('Batch'), refused: 'range-too-large' },
    REMOVE_REFUSED
  ),
  make(
    'append-stored',
    RANGE,
    { ...STORED, last: 100001 },
    edit([GROW], false),
    resized(100002),
    REMOVED_WORK
  ),
  make('resize-filtered', RANGE, {}, edit([SET, SHRINK], false), refused('Batch'), REMOVE_REFUSED),
  // Only the two rows that leave are checked.
  make('resize-stored', RANGE, STORED, edit([SHRINK], false), resized(4), {
    ...REMOVED_WORK,
    filterOwnerRows: 2,
  }),
  ...([CONVERT, DELETE] as const).flatMap((op) => {
    const kind = op === CONVERT ? 'convert' : 'delete';
    return [
      make(
        `${kind}-filtered`,
        REMOVE,
        {},
        edit([SET, op], false),
        refused('Batch'),
        REMOVE_REFUSED
      ),
      make(`${kind}-stored`, REMOVE, STORED, edit([op], false), REMOVED, REMOVED_WORK),
    ];
  }),
  make('items', ITEMS, {}, items(PAGE), FIRST, READ_WORK),
  make(
    'items-later',
    ITEMS,
    STORED,
    items({ ...PAGE, offset: 2 }),
    {
      ...SECOND,
      criterion: 'values',
    },
    READ_WORK
  ),
  make(
    'items-mixed',
    ITEMS,
    { numeric: true, stale: true },
    items(PAGE),
    {
      ...FIRST,
      total: 1,
      items: [['Red', 2, true]],
      other: { count: 1, first: 'Data!C3' },
      stale: { count: 1, first: 'Data!C6' },
    },
    READ_WORK
  ),
  make(
    'pages-edit',
    ITEMS,
    {},
    pages('edit'),
    {
      ...PAGED,
      current: {
        ...FIRST,
        total: 2,
        items: [
          ['Amber', 1, true],
          ['Red', 3, true],
        ],
      },
    },
    { ...PAGED_WORK, touchedPartChecks: 1, sheetIndexDeltas: 1 }
  ),
  make(
    'pages-column',
    ITEMS,
    {},
    pages('column'),
    {
      ...PAGED,
      current: {
        ...FIRST,
        total: 2,
        items: [
          ['Hold', 3, true],
          ['Ship', 2, true],
        ],
        blank: { count: 0, shown: true },
      },
    },
    { ...PAGED_WORK, filterItemCells: 9, touchedPartChecks: 0 }
  ),
  make('items-invalid', ITEMS_GUARD, { duplicate: 'Data' }, items(PAGE), BAD, BLOCKED),
  make(
    'visibility-invalid',
    [...READER_GUARD, VISIBILITY_SHEET],
    { duplicate: 'Data' },
    ([pkg], call) => visibility(new WorkbookDocumentStore(pkg!), call),
    BAD,
    BLOCKED
  ),
];

function variant(name: string, change: Partial<Pick<OwnerCase, 'books' | 'run'>>): OwnerCase {
  const base = FILTER_CASES.find((k) => k.check === `${OWNER}.filter.${name}`);
  if (!base) throw new Error('missing filter case');
  return { ...base, ...change };
}

export const FILTER_FAULTS: readonly (readonly [string, () => OwnerCase])[] = [
  ['filter-wrong-color', () => variant('set', { run: edit([{ ...SET, values: ['Blue'] }], true) })],
  ['filter-owner-lost', () => variant('set', { run: edit([SET], true, 'forget') })],
  ['filter-paint-rescan', () => variant('set', { run: edit([SET], true, 'rescan') })],
  ['filter-reveal-stored', () => variant('clear-stored', { run: edit([CLEAR], true, 'reveal') })],
  ['filter-skip-second-key', () => variant('excluded-undecided', { books: [book()] })],
  [
    'filter-reapply-other-cell',
    () => variant('reapply', { run: edit([SET, { ...EDIT, ref: 'C6' }, REAPPLY], true) }),
  ],
  ['filter-formula-absent', () => variant('stale', { books: [book()] })],
  ['filter-append-unset', () => variant('append-filtered', { run: edit([GROW], false) })],
  ['filter-resize-unset', () => variant('resize-filtered', { run: edit([SHRINK], false) })],
  [
    'filter-resize-reveal',
    () => variant('resize-stored', { run: edit([SHRINK], false, 'reveal') }),
  ],
  ['filter-hide-blanks', () => variant('hide-blanks', { run: edit([SET], false) })],
  ['filter-convert-unset', () => variant('convert-filtered', { run: edit([CONVERT], false) })],
  ['filter-delete-unset', () => variant('delete-filtered', { run: edit([DELETE], false) })],
  [
    'filter-convert-reveal',
    () => variant('convert-stored', { run: edit([CONVERT], false, 'reveal') }),
  ],
  ['items-rebuild', () => variant('pages-edit', { run: pages('edit', 'rebuild') })],
  ['items-stale', () => variant('pages-edit', { run: pages('edit', 'stale') })],
  ['items-other-column', () => variant('items', { run: items({ ...PAGE, column: 29 }) })],
  ['items-other-page', () => variant('items-later', { run: items(PAGE) })],
  ['items-wrong-sheet', () => variant('items-invalid', { books: [book({ duplicate: 'Other' })] })],
  [
    'visibility-wrong-sheet',
    () => variant('visibility-invalid', { books: [book({ duplicate: 'Other' })] }),
  ],
];
