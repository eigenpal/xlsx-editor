// The table.filter work check for sortTable (workbook-table-editing, task 2.2).
// The table spans B:E (x:table, CT_Table, ECMA-376 Part 1, 18.5.1.2).
// Its column ids differ from their positions (x:tableColumn, CT_TableColumn, 18.5.1.3).
// Only three records have x:row elements (CT_Row, 18.3.1.73). One has blank keys.
// The totals row has no @r. Its position must survive a gap after the last record.
//
// Each shared key indexes an x:si (CT_Rst, 18.4.8) in x:sst (CT_Sst, 18.4.9).
// Each output includes the stored id and the formula of its record (x:c, CT_Cell,
// 18.3.1.4 and x:f, CT_CellFormula, 18.3.1.40). The preview reads only D2.

import { NS_R, NS_X, c, row, type FixtureWorkbook } from '../../../fixtures/builder.ts';
import { TABLE_CONTENT_TYPE } from '../../../fixtures/table-cases.ts';
import { tablePreview } from '../../../../packages/core/src/cascade/table-preview.ts';
import {
  xmlPartOf,
  type XlsxPackage,
} from '../../../../packages/core/src/store/package/package.ts';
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
import { MOVED, OWNER, SORT_BOOK, SORT_KEYS, SORT_MOVE, SORT_SCAN, SORT_STRINGS } from './sites.ts';

const SHEET = '/xl/worksheets/sheet1.xml';
const TABLE = 'xl/tables/table1.xml';
const KEYS = [SORT_BOOK, SORT_KEYS, SORT_STRINGS];
const SCANNED = [...KEYS, SORT_SCAN];
const MOVING = [...SCANNED, SORT_MOVE, MOVED];
const SORT = {
  op: 'sortTable',
  sheet: 'Data',
  table: 'Batch',
  keys: [{ column: 17 }, { column: 31, descending: true }],
} as const satisfies WorkbookOp;

interface Trial {
  readonly last?: 7 | 1048575;
  readonly strings?: readonly [string, string];
  readonly staleKey?: boolean;
  readonly outside?: string;
  readonly recordFormula?: string;
  /** Whether the other sheet has a formatting rule that reads one record. */
  readonly rule?: boolean;
  /** Whether the table filter has a criterion. */
  readonly filtered?: boolean;
}

/** x:conditionalFormatting (CT_ConditionalFormatting, ECMA-376 Part 1, 18.3.1.18). */
const RULE =
  '<conditionalFormatting sqref="C1:C3"><cfRule type="expression" priority="1">' +
  '<formula>Data!$D$2&gt;1</formula></cfRule></conditionalFormatting>';
/** x:filterColumn (CT_FilterColumn, 18.3.2.7) of the first column. */
const CRITERION = '<filterColumn colId="0"><filters><filter val="z"/></filters></filterColumn>';

function sortBook({
  last = 7,
  strings = ['z', 'a'],
  staleKey,
  outside,
  recordFormula,
  rule,
  filtered,
}: Trial = {}): FixtureWorkbook {
  const total = last + 1;
  const table =
    `<table xmlns="${NS_X}" id="1" name="Batch" displayName="Batch" ref="B1:E${total}" totalsRowCount="1">` +
    `<autoFilter ref="B1:E${last}"${filtered ? `>${CRITERION}</autoFilter>` : '/>'}` +
    '<tableColumns count="4">' +
    '<tableColumn id="17" name="Group"/><tableColumn id="31" name="Rank"/>' +
    '<tableColumn id="6" name="Id"/><tableColumn id="42" name="Double"/>' +
    '</tableColumns></table>';
  const rows =
    row(1, [c('B1', 'Group'), c('C1', 'Rank'), c('D1', 'Id'), c('E1', 'Double')]) +
    row(2, [
      c('B2', 0, { t: 's' }),
      c('C2', 2),
      c('D2', 21),
      c('E2', 42, { f: recordFormula ?? 'D2*2' }),
    ]) +
    row(4, [c('D4', 99)], 'hidden="1"') +
    row(last, [
      c(`B${last}`, 1, { t: 's' }),
      c(`C${last}`, 1, staleKey ? { f: '1' } : {}),
      c(`D${last}`, 22),
      c(`E${last}`, 44, { f: `D${last}*2` }),
    ]) +
    `<row>${c(`D${total}`, 142)}</row>`;
  return {
    strings,
    sheets: [
      {
        name: 'Data',
        rows,
        afterPageSetup: '<tableParts count="1"><tablePart r:id="rIdT1"/></tableParts>',
        rels: [['rIdT1', `${NS_R}/table`, '../tables/table1.xml']],
      },
      {
        name: 'Other',
        rows: row(1, [c('A1', 142, { f: outside ?? `SUM(Data!D2:D${last})` })]),
        ...(rule ? { afterMerges: RULE } : {}),
      },
    ],
    extraParts: [[TABLE, TABLE_CONTENT_TYPE, new TextEncoder().encode(table)]],
  };
}

/** Read the stored cells without asking the cell index to verify its own output. */
function storedRows(pkg: XlsxPackage) {
  const data = child(xmlPartOf(pkg, SHEET)?.root, 'x:sheetData');
  return children(data, 'x:row')
    .slice(1)
    .map((r) => {
      const cells = children(r, 'x:c');
      const id = cells.find((c) => attr(c, 'r')?.startsWith('D'));
      const formula = cells.find((c) => attr(c, 'r')?.startsWith('E'));
      return [
        attr(r, 'r'),
        attr(id, 'r'),
        textOf(child(id, 'x:v')),
        attr(r, 'hidden') ?? '',
        textOf(child(formula, 'x:f')),
      ];
    });
}

/** x:sortState (CT_SortState, 18.3.1.92) holds the keys in order
 * (x:sortCondition, CT_SortCondition, 18.3.1.91) inside x:autoFilter (CT_AutoFilter, 18.3.1.2). */
function storedSort(pkg: XlsxPackage) {
  const root = xmlPartOf(pkg, `/${TABLE}`)?.root;
  const state = path(root, 'x:autoFilter', 'x:sortState');
  return [
    attr(state, 'ref'),
    ...children(state, 'x:sortCondition').map((key) => [
      attr(key, 'ref'),
      attr(key, 'descending') ?? '0',
    ]),
  ];
}

type Fault = 'rescan' | 'stale-preview' | 'ascending';

const runSort =
  (fault?: Fault): OwnerCase['run'] =>
  ([pkg], call, mark) => {
    const preview = call('tablePreview', tablePreview);
    const read = (p: XlsxPackage) => {
      const result = preview(p, 'Data', [1, 3, 1, 3]);
      if (!result.ok) throw new Error('D2 did not read');
      const item = result.tables[0]!;
      const id = item.cells[0]?.value?.value;
      return [id?.kind === 'number' ? id.value : null, item.table.filter?.sort?.conditions ?? 0];
    };
    const store = new WorkbookDocumentStore(pkg!);
    const before = read(pkg!);
    const op = fault === 'ascending' ? { ...SORT, keys: [{ column: 17 }, { column: 31 }] } : SORT;
    const result = call('transact', (ops: readonly WorkbookOp[]) => store.transact(ops))([op]);
    if (!result.ok)
      return {
        refused: result.rejection.code,
        subject: result.rejection.subject,
        unchanged: store.package === pkg && store.revision === 0 && !store.canUndo,
      };
    const after = mark(store.package, 'sorted');
    const paint = () => {
      // Fault on the small fixture only. Read all six records again before showing D2.
      if (fault === 'rescan') preview(after, 'Data', [1, 1, 6, 4]);
      const current = read(after);
      return fault === 'stale-preview' ? before : current;
    };
    return {
      committed: result.revision,
      tables: [storedSort(after)],
      rows: storedRows(after),
      preview: [before, read(after), paint()],
    };
  };

/** What a refusal tells the user to check, in place of the part or the element that stopped it. */
const runReason: OwnerCase['run'] = ([pkg], call) => {
  const store = new WorkbookDocumentStore(pkg!);
  const result = call('transact', (ops: readonly WorkbookOp[]) => store.transact(ops))([SORT]);
  if (result.ok) return { committed: result.revision };
  const { code, about } = result.rejection;
  const unchanged = store.package === pkg && store.revision === 0 && !store.canUndo;
  return { refused: code, about: [about?.kind, about?.name, about?.range], unchanged };
};
const REASON_WORK = {
  sortRecords: 3,
  sortKeyCells: 6,
  appliedOps: 0,
  refusedOps: 1,
  touchedPartChecks: 0,
};
const reason = (
  name: string,
  trial: Trial,
  refused: string,
  about: readonly (string | null)[]
): OwnerCase => ({
  check: `${OWNER}.sort.${name}`,
  ids: SCANNED,
  books: [sortBook(trial)],
  expected: { result: { refused, about, unchanged: true }, work: REASON_WORK },
  run: runReason,
});

// The two records with keys move to rows 2 and 3. The missing row 3 ranks
// before the explicit blank at row 4, so the hidden record moves to row 5.
function ordered(first: 21 | 22, last = 7) {
  const second = first === 21 ? 22 : 21;
  return {
    committed: 1,
    tables: [[`B2:E${last}`, [`B2:B${last}`, '0'], [`C2:C${last}`, '1']]],
    rows: [
      ['2', 'D2', String(first), '', 'D2*2'],
      ['3', 'D3', String(second), '', 'D3*2'],
      ['5', 'D5', '99', '1', ''],
      [String(last + 1), `D${last + 1}`, '142', '', ''],
    ],
    preview: [
      [21, 0],
      [first, 2],
      [first, 2],
    ],
  };
}

const KEY_WORK = {
  sortRecords: 3,
  sortKeyCells: 6,
  tablePartParses: 1,
  'table.definitionParses': 1,
  sharedListBuilds: 1,
  sharedListVisits: 2,
  sharedListCopies: 0,
};
const COMMITTED = {
  ...KEY_WORK,
  appliedOps: 1,
  refusedOps: 0,
  sortComparisons: 1,
  sortReferenceTexts: 1,
  sortRowsMoved: 3,
  touchedPartChecks: 1,
  // Validate five x:row elements before the edit and twice after it.
  touchedRowVisits: 15,
  sheetIndexBuilds: 3,
  sheetIndexCells: 29,
  'table.sheetBuilds': 3,
  'table.definitionReads': 2,
  'table.rowLookups': 3,
  'table.cellLookups': 3,
};
const REFUSED = {
  ...KEY_WORK,
  appliedOps: 0,
  refusedOps: 1,
  sortComparisons: 1,
  sortReferenceTexts: 1,
  sortRowsMoved: 0,
  'table.definitionReads': 1,
  'table.sheetBuilds': 1,
  touchedPartChecks: 0,
  sheetIndexBuilds: 2,
  sheetIndexCells: 15,
  'table.rowLookups': 1,
  'table.cellLookups': 1,
};
const check = (
  name: string,
  ids: readonly string[],
  trial: Trial,
  expected: OwnerCase['expected']
): OwnerCase => ({
  check: `${OWNER}.sort.${name}`,
  ids,
  books: [sortBook(trial)],
  expected,
  run: runSort(),
});

export const SORT_CASES: readonly OwnerCase[] = [
  check('shared', MOVING, {}, { result: ordered(22), work: COMMITTED }),
  check('last-row', MOVING, { last: 1048575 }, { result: ordered(22, 1048575), work: COMMITTED }),
  check(
    'tie',
    MOVING,
    { strings: ['a', 'A'] },
    {
      result: ordered(21),
      work: { ...COMMITTED, sortRowsMoved: 2 },
    }
  ),
  check(
    'stale-key',
    KEYS,
    { staleKey: true },
    {
      result: { refused: 'table-unverified', subject: 'Data!C7', unchanged: true },
      work: {
        ...REFUSED,
        sortComparisons: 0,
        sortReferenceTexts: 0,
        sheetIndexBuilds: 1,
        sheetIndexCells: 14,
      },
    }
  ),
  check(
    'outside',
    SCANNED,
    { outside: 'Data!D2' },
    {
      result: { refused: 'table-reference', subject: 'Other!A1', unchanged: true },
      work: REFUSED,
    }
  ),
  check(
    'late',
    MOVING,
    { recordFormula: 'D4*2' },
    {
      result: { refused: 'table-unverified', subject: 'Data!E2', unchanged: true },
      work: { ...REFUSED, sortRowsMoved: 1, 'table.sheetBuilds': 2 },
    }
  ),
  // The refusal names the rule and its range. The filter is the last reason: a refusal that names
  // it means that a clear is enough.
  reason('rule', { rule: true }, 'table-reference', ['conditional-formatting', 'Other', 'C1:C3']),
  reason('filtered', { filtered: true }, 'table-unverified', ['table-filter', 'Batch', null]),
  reason('filtered-rule', { filtered: true, rule: true }, 'table-reference', [
    'conditional-formatting',
    'Other',
    'C1:C3',
  ]),
];

const variant = (name: string, change: Partial<Pick<OwnerCase, 'books' | 'run'>>): OwnerCase => {
  const base = SORT_CASES.find((k) => k.check === `${OWNER}.sort.${name}`);
  if (!base) throw new Error('missing sort case');
  return { ...base, ...change };
};

export const SORT_FAULTS: readonly (readonly [string, () => OwnerCase])[] = [
  ['sort-wrong-string', () => variant('shared', { books: [sortBook({ strings: ['a', 'z'] })] })],
  ['sort-wrong-direction', () => variant('tie', { run: runSort('ascending') })],
  ['sort-missing-formula', () => variant('stale-key', { books: [sortBook()] })],
  ['sort-other-sheet', () => variant('outside', { books: [sortBook({ outside: 'Other!D2' })] })],
  ['sort-other-record', () => variant('late', { books: [sortBook({ recordFormula: 'D2*2' })] })],
  ['sort-rule-absent', () => variant('rule', { books: [sortBook()] })],
  ['sort-filter-absent', () => variant('filtered', { books: [sortBook()] })],
  ['sort-filter-only', () => variant('filtered-rule', { books: [sortBook({ filtered: true })] })],
  ['sort-stale-preview', () => variant('shared', { run: runSort('stale-preview') })],
  ['sort-paint-rescan', () => variant('shared', { run: runSort('rescan') })],
];
