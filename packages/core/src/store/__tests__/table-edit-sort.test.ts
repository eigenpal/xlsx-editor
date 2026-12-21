// `sortTable` (change `workbook-table-editing`, task 2.2): stable multi-key sorts of whole
// records, the rows that stay in place, and each refusal, which leaves the package as it was.
//
// The table `Items` is `Data!A1:D6` (`CT_Table`, ECMA-376 Part 1, 18.5.1.2): a header row, four
// records and a totals row. Records, by `Id`: 1 `pear` 5; 2 `Apple` 3; 3 `apple` 5, a hidden row
// with its own height (`x:row/@hidden`, `@ht`, 18.3.1.73); 4 `Fig` with no `Qty`. `Total` holds
// the calculated formula `Items[[#This Row],[Qty]]*2` (18.5.1.1). The sort saves its keys as the
// sort state of the table (`x:sortState`, `CT_SortState`, 18.3.1.92; `x:sortCondition`,
// `CT_SortCondition`, 18.3.1.91), inside `x:autoFilter` (`CT_AutoFilter`, 18.3.1.2).

import { beforeEach, describe, expect, test } from 'bun:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import {
  buildXlsx,
  c,
  row,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';
import { TABLE_CONTENT_TYPE } from '../../../../../scripts/fixtures/table-cases.ts';
import { canonicalPackageFingerprint, readXlsx, type XlsxPackage } from '../package/package.ts';
import { saveXlsx } from '../package-write/save.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { OpRejection, WorkbookOp } from '../store/ops.ts';
import { MAX_SORT_KEYS } from '../table-edit/sort.ts';
import { tableEditWorkTestRecorder } from '../table-edit/table-edit-work.ts';
import type { TableSortKey } from '../table-edit/table-op-types.ts';
import { TABLE_REL, cellText, fruitWorkbook, fruitXml, open } from './table-edit-helpers.ts';

const enc = new TextEncoder();
const work = tableEditWorkTestRecorder();
beforeEach(() => work.reset());

const TOTAL = 'Items[[#This Row],[Qty]]*2';
const ID = 1;
const NAME = 2;
const QTY = 3;

interface Options {
  /** The name stored on the first x:sheet, before decoding ST_Xstring. */
  readonly sheetName?: string;
  /** The cells of `Total`, by record row, in place of the calculated formula. */
  readonly totals?: (r: number) => string;
  /** More `x:table` content after `x:tableColumns`, and `x:autoFilter` content. */
  readonly tableTail?: string;
  readonly filter?: string;
  /** Sheet content before the merges, after them, and after the page setup. */
  readonly beforeMerges?: string;
  readonly afterMerges?: string;
  readonly merges?: readonly string[];
  /** Cells of a record row, by row, added after the table cells. */
  readonly extra?: (r: number) => string;
  /** The attributes of each record row. */
  readonly rowAttrs?: (r: number) => string;
  readonly qty?: (r: number, v: number | undefined) => string;
  readonly other?: string;
  readonly definedNames?: string;
  readonly rels?: readonly (readonly [string, string, string])[];
  /** `x:table` content before `x:tableColumns`, after the filter. */
  readonly beforeColumns?: string;
  /** The `x:autoFilter` of the table, or none with `false`. */
  readonly autoFilter?: boolean;
  readonly date1904?: boolean;
}

const RECORDS: readonly (readonly [number, string, number | undefined])[] = [
  [1, 'pear', 5],
  [2, 'Apple', 3],
  [3, 'apple', 5],
  [4, 'Fig', undefined],
];

function items(o: Options = {}): XlsxPackage {
  const rows = [row(1, [c('A1', 'Id'), c('B1', 'Name'), c('C1', 'Qty'), c('D1', 'Total')])];
  RECORDS.forEach(([id, name, qty], i) => {
    const r = i + 2;
    const cells = [
      c(`A${r}`, id),
      c(`B${r}`, name),
      o.qty ? o.qty(r, qty) : qty === undefined ? '' : c(`C${r}`, qty),
      o.totals ? o.totals(r) : c(`D${r}`, (qty ?? 0) * 2, { f: TOTAL }),
      o.extra?.(r) ?? '',
    ];
    const hidden = r === 4 ? 'hidden="1" ht="20" customHeight="1"' : '';
    rows.push(row(r, cells, [hidden, o.rowAttrs?.(r) ?? ''].filter(Boolean).join(' ')));
  });
  rows.push(row(6, [c('A6', 'Total'), c('C6', 8, { f: 'SUBTOTAL(109,Items[Qty])' })]));
  const table =
    `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Items" displayName="Items" ref="A1:D6" totalsRowCount="1">` +
    (o.autoFilter === false ? '' : `<autoFilter ref="A1:D5">${o.filter ?? ''}</autoFilter>`) +
    (o.beforeColumns ?? '') +
    '<tableColumns count="4"><tableColumn id="1" name="Id"/><tableColumn id="2" name="Name"/>' +
    '<tableColumn id="3" name="Qty" totalsRowFunction="sum"/>' +
    `<tableColumn id="4" name="Total"><calculatedColumnFormula>${TOTAL}</calculatedColumnFormula></tableColumn>` +
    `</tableColumns>${o.tableTail ?? ''}</table>`;
  const wb: FixtureWorkbook = {
    sheets: [
      {
        name: o.sheetName ?? 'Data',
        rows: rows.join(''),
        ...(o.beforeMerges ? { beforeMerges: o.beforeMerges } : {}),
        ...(o.merges ? { merges: o.merges } : {}),
        ...(o.afterMerges ? { afterMerges: o.afterMerges } : {}),
        afterPageSetup: '<tableParts count="1"><tablePart r:id="rIdT1"/></tableParts>',
        rels: [['rIdT1', TABLE_REL, '../tables/table1.xml'], ...(o.rels ?? [])],
      },
      { name: 'Other', rows: row(1, [o.other ? c('A1', 0, { f: o.other }) : c('A1', 1)]) },
    ],
    ...(o.definedNames ? { definedNames: o.definedNames } : {}),
    ...(o.date1904 ? { date1904: true } : {}),
    extraParts: [['xl/tables/table1.xml', TABLE_CONTENT_TYPE, enc.encode(table)]],
  };
  const read = readXlsx(buildXlsx(wb));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

type SortOp = Extract<WorkbookOp, { op: 'sortTable' }>;
const sort = (...keys: TableSortKey[]): SortOp => ({
  op: 'sortTable',
  sheet: 'Data',
  table: 'Items',
  keys,
});
const caseSort = (...keys: TableSortKey[]): SortOp => ({ ...sort(...keys), caseSensitive: true });

/** The `Id` of each record, in sheet order. */
const ids = (pkg: XlsxPackage) => [2, 3, 4, 5].map((r) => cellText(pkg, 'Data', r - 1, 0));
const sheetXml = (pkg: XlsxPackage) =>
  strFromU8(unzipSync(saveXlsx(pkg))['xl/worksheets/sheet1.xml']!);
const tableXml = (pkg: XlsxPackage) => strFromU8(unzipSync(saveXlsx(pkg))['xl/tables/table1.xml']!);
/** The saved `x:sortState` of the table, or undefined. */
const stateXml = (pkg: XlsxPackage) => tableXml(pkg).match(/<sortState.*?<\/sortState>/)?.[0];
const rowXml = (pkg: XlsxPackage, r: number) =>
  sheetXml(pkg).match(new RegExp(`<row r="${r}"[^>]*>.*?</row>`))?.[0];
function reload(pkg: XlsxPackage): XlsxPackage {
  const read = readXlsx(saveXlsx(pkg));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

function sorted(pkg: XlsxPackage, op: WorkbookOp): WorkbookDocumentStore {
  const store = new WorkbookDocumentStore(pkg);
  const r = store.transact([op]);
  if (!r.ok) throw new Error(JSON.stringify(r.rejection));
  return store;
}

function refusal(pkg: XlsxPackage, op: WorkbookOp): OpRejection | undefined {
  const store = new WorkbookDocumentStore(pkg);
  const before = canonicalPackageFingerprint(store.package);
  const r = store.transact([op]);
  if (r.ok) return undefined;
  expect(canonicalPackageFingerprint(store.package)).toBe(before);
  return r.rejection;
}
const refused = (pkg: XlsxPackage, op: WorkbookOp) => refusal(pkg, op)?.code ?? 'ok';

/** `pkg` with the XML of the sheet `Data` changed by `edit`. */
function editSheet(pkg: XlsxPackage, edit: (xml: string) => string): XlsxPackage {
  const files = unzipSync(saveXlsx(pkg));
  const name = 'xl/worksheets/sheet1.xml';
  const xml = strFromU8(files[name]!);
  const next = edit(xml);
  expect(next).not.toBe(xml);
  files[name] = strToU8(next);
  const read = readXlsx(zipSync(files));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

describe('the order of the records', () => {
  test('one key, ascending: equal keys keep their order, and a blank comes last', () => {
    expect(ids(sorted(items(), sort({ column: QTY })).package)).toEqual(['2', '1', '3', '4']);
  });

  test('one key, descending: equal keys keep their order, and a blank still comes last', () => {
    expect(ids(sorted(items(), sort({ column: QTY, descending: true })).package)).toEqual([
      '1',
      '3',
      '2',
      '4',
    ]);
  });

  test('a second key orders the records that the first leaves equal', () => {
    const qtyThenName = (descending: boolean) =>
      ids(sorted(items(), sort({ column: QTY }, { column: NAME, descending })).package);
    expect(qtyThenName(true)).toEqual(['2', '1', '3', '4']);
    expect(qtyThenName(false)).toEqual(['2', '3', '1', '4']);
  });

  test('text compares without case unless the sort is case sensitive', () => {
    expect(ids(sorted(items(), sort({ column: NAME })).package)).toEqual(['2', '3', '4', '1']);
    expect(ids(sorted(items(), caseSort({ column: NAME })).package)).toEqual(['2', '4', '3', '1']);
  });

  test('numbers come before text, text before booleans, booleans before errors', () => {
    const mixed = items({
      qty: (r) =>
        [c('C2', true), c('C3', 'x'), `<c r="C4" t="e"><v>#N/A</v></c>`, c('C5', 7)][r - 2]!,
    });
    expect(ids(sorted(mixed, sort({ column: QTY })).package)).toEqual(['4', '2', '1', '3']);
    expect(ids(sorted(mixed, sort({ column: QTY, descending: true })).package)).toEqual([
      '3',
      '1',
      '2',
      '4',
    ]);
  });

  test('an order that moves nothing writes only the sort state, and a second sort nothing', () => {
    const pkg = items();
    const store = sorted(pkg, sort({ column: ID }));
    expect(sheetXml(store.package)).toBe(sheetXml(pkg));
    expect(stateXml(store.package)).toBe(
      '<sortState ref="A2:D5"><sortCondition ref="A2:A5"/></sortState>'
    );
    const again = store.package;
    expect(store.transact([sort({ column: ID })]).ok).toBe(true);
    expect(store.package).toBe(again);
  });
});

describe('dates (18.17.4, 18.17.4.1)', () => {
  // A `t="d"` cell holds an ISO 8601 date, time or date and time (`ST_CellType`, 18.18.11). The
  // sort orders it as its serial date-time, so dates and serial numbers compare as numbers.
  const dated = (values: readonly string[], o: Options = {}) =>
    items({
      ...o,
      qty: (r) => {
        const v = values[r - 2]!;
        return /^[0-9.]+$/.test(v) ? c(`C${r}`, Number(v)) : `<c r="C${r}" t="d"><v>${v}</v></c>`;
      },
    });

  test('dates, times and serial numbers sort by their serial date-time', () => {
    // 2026-01-05T18:00 is 46027.75; 1899-12-31T12:00 is 1.5; 08:30 is 0.354...
    const pkg = dated(['2026-01-05T18:00:00', '1899-12-31T12:00:00', '46027.5', '08:30:00']);
    expect(ids(sorted(pkg, sort({ column: QTY })).package)).toEqual(['4', '2', '3', '1']);
    expect(ids(sorted(pkg, sort({ column: QTY, descending: true })).package)).toEqual([
      '1',
      '3',
      '2',
      '4',
    ]);
  });

  test('a filter on a neighboring table controls the same rows, even with no stored cells', () => {
    const book = fruitWorkbook();
    const [sheet] = book.sheets;
    const second = fruitXml('', 'D1:E2').replace('id="3"', 'id="4"').replaceAll('Fruit', 'Veg');
    const wrap = (value: string) =>
      `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:m="urn:example:alternative"><mc:Choice Requires="m">${value}</mc:Choice><mc:Fallback>${value}</mc:Fallback></mc:AlternateContent>`;
    const column = '<filterColumn colId="0"><filters><filter val="show"/></filters></filterColumn>';
    const other = (active: boolean | 'wrapped' | 'column') =>
      open({
        sheets: [
          {
            ...sheet!,
            afterPageSetup:
              '<tableParts count="2"><tablePart r:id="rIdT1"/><tablePart r:id="rIdT2"/></tableParts>',
            rels: [...sheet!.rels!, ['rIdT2', TABLE_REL, '../tables/table2.xml']],
            rows:
              row(1, [c('A1', 'Item'), c('B1', 'Qty'), c('D1', 'Item'), c('E1', 'Qty')]) +
              row(2, [c('A2', 'Pear'), c('B2', 1)], 'hidden="1"') +
              row(3, [c('A3', 'Apple'), c('B3', 2)]),
          },
        ],
        extraParts: [
          ...book.extraParts!,
          [
            'xl/tables/table2.xml',
            TABLE_CONTENT_TYPE,
            enc.encode(
              active
                ? second.replace(
                    '<autoFilter ref="D1:E2"/>',
                    active === 'wrapped'
                      ? wrap(`<autoFilter ref="D1:E2">${column}</autoFilter>`)
                      : `<autoFilter ref="D1:E2">${active === 'column' ? wrap(column) : column}</autoFilter>`
                  )
                : second
            ),
          ],
        ],
      });
    const op: SortOp = { op: 'sortTable', sheet: 'S', table: 'Fruit', keys: [{ column: 1 }] };
    expect(refused(other(true), op)).toBe('table-reference');
    expect(refused(other('wrapped'), op)).toBe('table-reference');
    expect(refused(other('column'), op)).toBe('table-reference');
    expect(refused(other(false), op)).toBe('ok');
  });

  test('a reference in a rule can shift into the record from the left', () => {
    const book = fruitWorkbook({ table: fruitXml('', 'C1:D3') });
    const rule = (formula: string) =>
      open({
        ...book,
        sheets: [
          {
            ...book.sheets[0]!,
            rows:
              row(1, [c('C1', 'Item'), c('D1', 'Qty')]) +
              row(2, [c('C2', 'Pear'), c('D2', 1)]) +
              row(3, [c('C3', 'Apple'), c('D3', 2)]),
            afterMerges: `<conditionalFormatting sqref="C2:D3"><cfRule type="expression" priority="1"><formula>${formula}="Pear"</formula></cfRule></conditionalFormatting>`,
          },
        ],
      });
    const op: SortOp = { op: 'sortTable', sheet: 'S', table: 'Fruit', keys: [{ column: 1 }] };
    expect(refused(rule('B$2'), op)).toBe('table-reference');
    expect(refused(rule('$B$2'), op)).toBe('ok');
    expect(refused(rule('C2'), op)).toBe('ok');
  });

  test('the date system of the workbook places the dates among the numbers (18.2.28)', () => {
    // 1904-01-02 is 1 in the 1904 date system and 1463 in the 1900 one.
    const values = ['1904-01-02', '100', '1', '2'];
    expect(ids(sorted(dated(values), sort({ column: QTY })).package)).toEqual(['3', '4', '2', '1']);
    const in1904 = dated(values, { date1904: true });
    const parts = unzipSync(saveXlsx(in1904));
    const key = 'xl/workbook.xml';
    parts[key] = strToU8(strFromU8(parts[key]!).replace(/date1904="[^"]+"/, 'date1904=" true "'));
    const read = readXlsx(zipSync(parts));
    if (!read.ok) throw new Error(JSON.stringify(read.error));
    expect(ids(sorted(read.pkg, sort({ column: QTY })).package)).toEqual(['1', '3', '4', '2']);
    parts[key] = strToU8(
      strFromU8(parts[key]!).replace(
        /<workbookPr[^>]*\/>/,
        '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:m="urn:example:alternative"><mc:Choice Requires="m"><workbookPr date1904="true"/></mc:Choice><mc:Fallback><workbookPr date1904="true"/></mc:Fallback></mc:AlternateContent>'
      )
    );
    const alt = readXlsx(zipSync(parts));
    if (!alt.ok) throw new Error(JSON.stringify(alt.error));
    expect(refused(alt.pkg, sort({ column: QTY }))).toBe('table-unverified');
    expect(ids(sorted(in1904, sort({ column: QTY })).package)).toEqual(['1', '3', '4', '2']);
  });

  test('a date that does not read refuses the sort', () => {
    for (const bad of ['2026-02-29', '2026-01-01T24:00:00', '2026-01-01Z', '0000-01-01'])
      expect(refusal(dated([bad, '1', '2', '3']), sort({ column: QTY }))?.detail).toContain(
        'a date that does not read'
      );
  });
});

describe('the saved sort state (18.3.1.92, 18.3.1.91)', () => {
  test('the keys, in order, inside the filter of the table, after save and reopen', () => {
    const store = sorted(items(), sort({ column: QTY, descending: true }, { column: NAME }));
    const reopened = reload(store.package);
    expect(tableXml(reopened)).toContain(
      '<autoFilter ref="A1:D5"><sortState ref="A2:D5"><sortCondition descending="1" ref="C2:C5"/><sortCondition ref="B2:B5"/></sortState></autoFilter><tableColumns'
    );
    // Another direction of the same key replaces the sort state.
    const up = sorted(reopened, sort({ column: QTY }, { column: NAME }));
    expect(stateXml(reload(up.package))).toBe(
      '<sortState ref="A2:D5"><sortCondition ref="C2:C5"/><sortCondition ref="B2:B5"/></sortState>'
    );
    // The same sort of the reopened records changes nothing.
    const again = new WorkbookDocumentStore(reopened);
    expect(again.transact([sort({ column: QTY, descending: true }, { column: NAME })]).ok).toBe(
      true
    );
    expect(again.package).toBe(reopened);
  });

  test('a case-sensitive sort saves `caseSensitive`', () => {
    const store = sorted(items(), caseSort({ column: NAME }));
    expect(stateXml(reload(store.package))).toBe(
      '<sortState ref="A2:D5" caseSensitive="1"><sortCondition ref="B2:B5"/></sortState>'
    );
  });

  test('a table with no filter saves it before its columns (18.5.1.2)', () => {
    const store = sorted(items({ autoFilter: false }), sort({ column: QTY }));
    expect(tableXml(reload(store.package))).toContain(
      'totalsRowCount="1"><sortState ref="A2:D5"><sortCondition ref="C2:C5"/></sortState><tableColumns'
    );
  });

  test('the filter keeps its extension list after the sort state', () => {
    const ext = '<extLst><ext uri="{00000000-0000-0000-0000-000000000001}"><q/></ext></extLst>';
    const store = sorted(items({ filter: ext }), sort({ column: QTY }));
    expect(tableXml(reload(store.package))).toContain(
      '<sortCondition ref="C2:C5"/></sortState><extLst>'
    );
  });

  test('a new sort replaces the sort state of the table, in either place', () => {
    const old = '<sortState ref="A2:D5"><sortCondition ref="A2:A5" descending="1"/></sortState>';
    for (const o of [
      { filter: old },
      { beforeColumns: old },
      { autoFilter: false, beforeColumns: old },
    ]) {
      const store = sorted(items(o), sort({ column: NAME }));
      const xml = tableXml(reload(store.package));
      expect(xml.match(/<sortState/g)?.length).toBe(1);
      // In the filter when the table has one, else before the columns.
      expect(xml).toContain(
        o.autoFilter === false ? '</sortState><tableColumns' : '</sortState></autoFilter>'
      );
      expect(stateXml(store.package)).toBe(
        '<sortState ref="A2:D5"><sortCondition ref="B2:B5"/></sortState>'
      );
    }
  });

  test('undo and redo put back the sort state with the records', () => {
    const pkg = items();
    const store = sorted(pkg, sort({ column: QTY }));
    expect(store.undo().ok).toBe(true);
    expect(tableXml(store.package)).toBe(tableXml(pkg));
    expect(stateXml(store.package)).toBeUndefined();
    expect(store.redo().ok).toBe(true);
    expect(stateXml(reload(store.package))).toBe(
      '<sortState ref="A2:D5"><sortCondition ref="C2:C5"/></sortState>'
    );
  });

  test('a sort state that holds what a new one would drop refuses the sort', () => {
    const state = (attrs: string, inner = '<sortCondition ref="C2:C5"/>') =>
      items({ filter: `<sortState ref="A2:D5"${attrs}>${inner}</sortState>` });
    const ext = '<extLst><ext uri="{00000000-0000-0000-0000-000000000002}"/></extLst>';
    for (const pkg of [
      state(' columnSort="1"'),
      state(' columnSort=" true "'),
      state(' another="keep"'),
      state('', '<sortCondition ref="C2:C5" xmlns:q="urn:q" q:keep="keep-me"/>'),
      state('', '<sortCondition ref="C2:C5" more="keep"/>'),
      state('', '<sortCondition ref="C2:C5"><q:keep xmlns:q="urn:q"/></sortCondition>'),
      state(' xmlns:q="urn:q" q:keep="1"'),
      state('', `<sortCondition ref="C2:C5"/>${ext}`),
    ])
      expect(refused(pkg, sort({ column: QTY }))).toBe('table-unverified');
    // A sort state that the sort replaces: an icon or a custom list of an older sort.
    const icon = state(
      '',
      '<sortCondition ref="C2:C5" sortBy="icon" iconSet="3Arrows" iconId="1"/>'
    );
    expect(stateXml(sorted(icon, sort({ column: QTY })).package)).toBe(
      '<sortState ref="A2:D5"><sortCondition ref="C2:C5"/></sortState>'
    );
  });
});

describe('the dimension of the sheet (18.3.1.35)', () => {
  test('a record that moves past the stored dimension widens it', () => {
    const narrow = editSheet(items(), (xml) =>
      xml.replace('<sheetViews>', '<dimension ref="A1:D3"/><sheetViews>')
    );
    // Descending by `Id`: record 4 moves from row 5 to row 2, and record 1 from row 2 to row 5.
    const store = sorted(narrow, sort({ column: ID, descending: true }));
    expect(sheetXml(reload(store.package))).toContain('<dimension ref="A1:D5"/>');
  });

  test('a dimension that holds the moved records stays as it was', () => {
    const wide = editSheet(items(), (xml) =>
      xml.replace('<sheetViews>', '<dimension ref="A1:H9"/><sheetViews>')
    );
    const store = sorted(wide, sort({ column: ID, descending: true }));
    expect(sheetXml(store.package)).toContain('<dimension ref="A1:H9"/>');
  });
});

describe('a record moves whole', () => {
  test('the header and totals rows stay, and each record keeps its cells and row settings', () => {
    const pkg = items();
    // Descending: records 1, 3, 2, 4. Record 3 (hidden, 20 points high) moves from row 4 to 3.
    const store = sorted(pkg, sort({ column: QTY, descending: true }));
    expect(rowXml(store.package, 1)).toBe(rowXml(pkg, 1));
    expect(rowXml(store.package, 6)).toBe(rowXml(pkg, 6));
    expect(rowXml(store.package, 2)).toBe(rowXml(pkg, 2));
    expect(rowXml(store.package, 3)).toBe(
      '<row r="3" hidden="1" ht="20" customHeight="1"><c r="A3"><v>3</v></c><c r="B3" t="inlineStr"><is><t xml:space="preserve">apple</t></is></c><c r="C3"><v>5</v></c><c r="D3"><f>Items[[#This Row],[Qty]]*2</f><v>10</v></c></row>'
    );
    expect(rowXml(store.package, 4)).toBe(
      '<row r="4"><c r="A4"><v>2</v></c><c r="B4" t="inlineStr"><is><t xml:space="preserve">Apple</t></is></c><c r="C4"><v>3</v></c><c r="D4"><f>Items[[#This Row],[Qty]]*2</f><v>6</v></c></row>'
    );
    expect(rowXml(store.package, 5)).toBe(rowXml(pkg, 5));
  });

  test('a formula that names its own row moves with its record', () => {
    const pkg = items({ totals: (r) => c(`D${r}`, 0, { f: `C${r}*2+$A$1` }) });
    const store = sorted(pkg, sort({ column: QTY }));
    // Record 2 moves from row 3 to row 2; record 4 stays in row 5.
    expect(rowXml(store.package, 2)).toContain('<c r="D2"><f>C2*2+$A$1</f>');
    expect(rowXml(store.package, 3)).toContain('<c r="D3"><f>C3*2+$A$1</f>');
    expect(rowXml(store.package, 5)).toContain('<c r="D5"><f>C5*2+$A$1</f>');
  });

  test('an empty record, with no row element, moves as a blank record', () => {
    // Record 2 (row 3) has no `x:row`: its keys are blank, so it comes last.
    const files = unzipSync(saveXlsx(items()));
    const name = 'xl/worksheets/sheet1.xml';
    files[name] = strToU8(strFromU8(files[name]!).replace(/<row r="3"[^>]*>.*?<\/row>/, ''));
    const read = readXlsx(zipSync(files));
    if (!read.ok) throw new Error(JSON.stringify(read.error));
    const store = sorted(read.pkg, sort({ column: ID, descending: true }));
    expect(ids(store.package)).toEqual(['4', '3', '1', undefined]);
    expect(rowXml(store.package, 5)).toBeUndefined();
  });

  test('undo, redo, save and reopen give the same records', () => {
    const pkg = items();
    const store = sorted(pkg, sort({ column: QTY, descending: true }, { column: NAME }));
    const after = ids(store.package);
    expect(after).toEqual(['3', '1', '2', '4']);
    expect(ids(reload(store.package))).toEqual(after);
    expect(store.undo().ok).toBe(true);
    // Undo puts the sheet back; the full calculation flag stays set (design D3).
    expect(sheetXml(store.package)).toBe(sheetXml(pkg));
    expect(store.redo().ok).toBe(true);
    expect(ids(reload(store.package))).toEqual(after);
    // A second sort of the sorted records.
    const again = sorted(reload(store.package), sort({ column: ID, descending: true }));
    expect(ids(again.package)).toEqual(['4', '3', '2', '1']);
    expect(rowXml(reload(again.package), 3)).toContain('hidden="1" ht="20" customHeight="1"');
  });

  test('a missing last record cannot pull implicit totals and later rows into the table', () => {
    // Implicit x:row and x:c positions (CT_Row, 18.3.1.73 and CT_Cell, 18.3.1.4).
    const p = editSheet(items(), (xml) =>
      xml
        .replace(/<row r="3"[^>]*>.*?<\/row>/, '')
        .replace('<row r="6">', '<row>')
        .replace(
          '</sheetData>',
          '<row><c><v>42</v></c></row><row><c r="A8"><v>43</v></c></row></sheetData>'
        )
    );
    const tail = (pkg: XlsxPackage) => [5, 6, 7, 8].map((row) => cellText(pkg, 'Data', row - 1, 0));
    const expected = [undefined, 'Total', '42', '43'];
    expect(tail(p)).toEqual(['4', 'Total', '42', '43']);
    const store = sorted(p, sort({ column: ID, descending: true }));
    expect(tail(store.package)).toEqual(expected);
    expect(tail(reload(store.package))).toEqual(expected);
    expect(sheetXml(store.package)).toContain('<row r="6">');
    expect(store.undo().ok).toBe(true);
    expect(sheetXml(store.package)).toEqual(sheetXml(p));
    expect(store.redo().ok).toBe(true);
    expect(tail(reload(store.package))).toEqual(expected);
  });

  test('a million missing rows take no key reads and preserve the rank of an explicit blank', () => {
    const files = unzipSync(saveXlsx(items({ totals: () => '' })));
    const table = 'xl/tables/table1.xml',
      sheet = 'xl/worksheets/sheet1.xml';
    files[table] = strToU8(
      strFromU8(files[table]!).replace('A1:D6', 'A1:D1000006').replace('A1:D5', 'A1:D1000005')
    );
    const records =
      row(2, [c('A2', 1), c('C2', 10)]) +
      row(100, [c('A100', 2)]) +
      row(1000005, [c('A1000005', 3), c('C1000005', 1)]) +
      row(1000006, [c('A1000006', 'Total')]);
    files[sheet] = strToU8(
      strFromU8(files[sheet]!).replace(/<row r="2".*?<\/sheetData>/, records + '</sheetData>')
    );
    const read = readXlsx(zipSync(files));
    if (!read.ok) throw Error('missing case');
    const store = sorted(read.pkg, sort({ column: QTY }));
    const w = work.snapshot();
    expect([w.sortRecords, w.sortKeyCells]).toEqual([3, 3]);
    const pkg = reload(store.package);
    expect([2, 3, 100, 101, 1000005, 1000006].map((n) => cellText(pkg, 'Data', n - 1, 0))).toEqual([
      '3',
      '1',
      undefined,
      '2',
      undefined,
      'Total',
    ]);
  });

  test('a sort never creates a second state beside alternate content', () => {
    const state = '<sortState ref="A2:D5"><sortCondition ref="C2:C5"/></sortState>';
    const alternate =
      '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:p="urn:example:extra"><mc:Choice Requires="p">' +
      state +
      '</mc:Choice><mc:Fallback>' +
      state +
      '</mc:Fallback></mc:AlternateContent>';
    expect(refused(items({ filter: alternate }), sort({ column: ID }))).toBe('table-unverified');
    expect(refused(items({ beforeColumns: alternate }), sort({ column: ID }))).toBe(
      'table-unverified'
    );
  });

  test('an outside rule or computed address cannot silently name a different item', () => {
    const rule = (target: string, formula: string) =>
      items({
        afterMerges: `<conditionalFormatting sqref="${target}"><cfRule type="expression" priority="1"><formula>${formula}</formula></cfRule></conditionalFormatting>`,
      });
    const byQty = sort({ column: QTY });
    expect(refused(rule('D1', 'B2&gt;1'), byQty)).toBe('table-reference');
    expect(refused(rule('D1', 'B9&gt;1'), byQty)).toBe('ok');
    expect(refused(rule('F2', 'ABS(B2:B5)&gt;1'), byQty)).toBe('table-reference');
    expect(refused(rule('F2', 'SUM(ABS(B2:B5))&gt;1'), byQty)).toBe('table-reference');
    expect(refused(rule('F2', 'SUM(B2:B5)&gt;1'), byQty)).toBe('ok');
    expect(refused(items({ other: 'INDIRECT ("Data!C3")' }), byQty)).toBe('table-reference');
    expect(refused(rule('B2:B5', 'B3&gt;1'), byQty)).toBe('table-reference');
    expect(refused(rule('B2:B5', 'B2&gt;1'), byQty)).toBe('ok');
    const threshold = items({
      afterMerges:
        '<conditionalFormatting sqref="D1"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="formula" val="$B$2"/><cfvo type="max"/><color rgb="FF112233"/></dataBar></cfRule></conditionalFormatting>',
    });
    expect(refused(threshold, byQty)).toBe('table-reference');
    for (const other of [
      'INDIRECT("Data!C3")',
      'OFFSET(Data!A1,2,2)',
      'INDEX(Data!C2:C5,1)',
      'INDEX(Items[Qty],1)',
    ]) {
      expect(refused(items({ other }), byQty)).toBe('table-reference');
      expect(refused(items({ totals: (r) => c(`D${r}`, 2, { f: other }) }), byQty)).toBe(
        'table-unverified'
      );
    }
  });

  test('the work is the records, their key cells and the comparisons', () => {
    sorted(items(), sort({ column: QTY }, { column: NAME }));
    const w = work.snapshot();
    expect([w.sortRecords, w.sortKeyCells]).toEqual([4, 8]);
    // A stable sort of 4 records makes at most 4 * 3 / 2 comparisons.
    expect(w.sortComparisons).toBeGreaterThan(0);
    expect(w.sortComparisons).toBeLessThanOrEqual(6);
    // Records 2, 3, 1, 4: three rows move, and record 4 stays.
    expect(w.sortRowsMoved).toBe(3);
  });
});

describe('refusals leave the package as it was', () => {
  test('keys', () => {
    const pkg = items();
    expect(refused(pkg, sort())).toBe('bad-value');
    const many = Array.from({ length: MAX_SORT_KEYS + 1 }, () => ({ column: ID }));
    expect(refused(pkg, sort(...many))).toBe('bad-value');
    expect(refused(pkg, sort({ column: ID }, { column: ID }))).toBe('bad-value');
    expect(refused(pkg, sort({ column: 1.5 }))).toBe('bad-value');
    expect(refused(pkg, sort({ column: ID, descending: 'yes' as never }))).toBe('bad-value');
    expect(refused(pkg, sort({ column: 9 }))).toBe('table-unknown');
    // The case policy is one per sort (18.3.1.92), never one per key.
    expect(refused(pkg, sort({ column: NAME, caseSensitive: true } as never))).toBe('bad-value');
    expect(refused(pkg, { ...sort({ column: NAME }), caseSensitive: 1 as never })).toBe(
      'bad-value'
    );
  });

  test('alternate values and formulas cannot stand for a missing key', () => {
    const mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
    const alt =
      '<mc:AlternateContent><mc:Choice Requires="p"><v>5</v></mc:Choice><mc:Fallback><v>5</v></mc:Fallback></mc:AlternateContent>';
    const nested = '<p:wrap mc:ProcessContent="p:wrap"><f>1</f></p:wrap><v>5</v>';
    for (const content of [alt, nested]) {
      const pkg = items({
        qty: (r) =>
          `<c r="C${r}" xmlns:mc="${mc}" xmlns:p="urn:example:extra" mc:Ignorable="p">${content}</c>`,
      });
      expect(refused(pkg, sort({ column: QTY }))).toBe('table-unverified');
    }
  });

  test('a formula with nested content and a wrapped rich run remain intact', () => {
    const inner = '<q:keep xmlns:q="urn:example:extra" value="keep-me"/>';
    const withFormula = items({ totals: (r) => `<c r="D${r}"><f>C${r}*2${inner}</f><v>4</v></c>` });
    const byQty = sort({ column: QTY });
    const before = sheetXml(withFormula);
    expect(refused(withFormula, byQty)).toBe('table-unverified');
    expect(sheetXml(withFormula)).toBe(before);
    for (const text of [`<t>Z${inner}</t>`, `<r>${inner}</r>`, `<r><t>Z${inner}</t></r>`]) {
      const key = items({ qty: (r) => `<c r="C${r}" t="inlineStr"><is>${text}</is></c>` });
      expect(refused(key, byQty)).toBe('table-unverified');
    }
  });

  test('a stale key: a key cell with a formula, which an edit can have made stale', () => {
    const formula = items({ qty: (r, v) => c(`C${r}`, v ?? 0, { f: '$A$1+1' }) });
    const r = refusal(formula, sort({ column: QTY }));
    expect(r?.code).toBe('table-unverified');
    expect(r?.detail).toContain('needs a calculation');
    // A child of a shared formula is a formula cell too (`x:f/@t="shared"`, 18.3.1.40).
    const shared = items({
      qty: (r) =>
        r === 2
          ? `<c r="C2"><f t="shared" ref="C2:C5" si="0">$A$1+1</f><v>2</v></c>`
          : `<c r="C${r}"><f t="shared" si="0"/><v>2</v></c>`,
    });
    expect(refusal(shared, sort({ column: QTY }))?.detail).toContain('needs a calculation');
    const bad = items({ qty: (r) => `<c r="C${r}"><v>x${r}</v></c>` });
    expect(refused(bad, sort({ column: QTY }))).toBe('table-unverified');
    // A formula outside the keys moves with its record.
    expect(refused(formula, sort({ column: ID, descending: true }))).toBe('ok');
  });

  test('protection', () => {
    const locked = items({ beforeMerges: '<sheetProtection sheet="1"/>' });
    expect(refused(locked, sort({ column: QTY }))).toBe('locked');
    const range = (sqref: string) =>
      items({
        beforeMerges: `<protectedRanges><protectedRange name="R" sqref="${sqref}"/></protectedRanges>`,
      });
    expect(refused(range('B3'), sort({ column: QTY }))).toBe('locked');
    expect(refused(range('H1:H9'), sort({ column: QTY }))).toBe('ok');
  });

  test('hidden rows: a filter with criteria, which hides rows, and a sort state of the sheet', () => {
    // Row 4 is hidden. With criteria (`x:filterColumn`, 18.3.2.7) it can be a row that the filter
    // hides, which a sort of all records would show among the others.
    const button = items({ filter: '<filterColumn colId="0" showButton="0"/>' });
    expect(refused(button, sort({ column: QTY }))).toBe('ok');
    const filtered = items({
      filter: '<filterColumn colId="0"><filters><filter val="1"/></filters></filterColumn>',
    });
    expect(refused(filtered, sort({ column: QTY }))).toBe('table-unverified');
    // A sort state of the sheet that meets the records would no longer describe them.
    const sheetState = (ref: string) =>
      editSheet(items(), (xml) =>
        xml.replace('</sheetData>', `</sheetData><sortState ref="${ref}"/>`)
      );
    expect(refused(sheetState('A3:D5'), sort({ column: QTY }))).toBe('table-unverified');
    expect(refused(sheetState('A8:D9'), sort({ column: QTY }))).toBe('ok');
  });

  test('a second sort state on one owner leaves both states untouched', () => {
    const state = '<sortState ref="A2:D5"><sortCondition ref="C2:C5"/></sortState>';
    for (const opts of [{ beforeColumns: state + state }, { filter: state + state }])
      expect(refused(items(opts), sort({ column: QTY }))).toBe('table-unverified');
  });

  test('sheet flags and a filter on different columns still apply to the whole row', () => {
    const active =
      '<autoFilter ref="F1:F4"><filterColumn colId="0"><filters><filter val="12"/></filters></filterColumn></autoFilter>';
    expect(refused(items({ beforeMerges: active }), sort({ column: ID, descending: true }))).toBe(
      'table-unverified'
    );
    expect(
      refused(
        items({ beforeMerges: active.replace('F1:F4', 'F7:F10') }),
        sort({ column: ID, descending: true })
      )
    ).toBe('ok');
    expect(
      refused(items({ beforeMerges: '<sheetProtection sheet=" true "/>' }), sort({ column: QTY }))
    ).toBe('locked');
    expect(refused(items({ rowAttrs: () => 'collapsed=" 1 "' }), sort({ column: QTY }))).toBe(
      'table-unverified'
    );
  });

  test('a fixed rule can select a record by name, by row or through ignorable content', () => {
    const definedNames = '<definedName name="QtyValues">Data!$C$2:$C$5</definedName>';
    const extra =
      ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:demo="urn:example:opt" mc:Ignorable="demo"';
    for (const expr of [
      'ABS(QtyValues)',
      'SUM(Items[[#This Row],[Qty]])',
      'C2<demo:keep>0</demo:keep>',
    ]) {
      const afterMerges = `<conditionalFormatting sqref="F2"><cfRule type="expression" priority="1"><formula${extra}>${expr}&gt;1</formula></cfRule></conditionalFormatting>`;
      expect(refused(items({ afterMerges, definedNames }), sort({ column: QTY }))).toBe(
        'table-reference'
      );
    }
    expect(refused(items({ definedNames, other: 'SUM(QtyValues)' }), sort({ column: QTY }))).toBe(
      'ok'
    );
    expect(refused(items({ definedNames, other: 'ABS(QtyValues)' }), sort({ column: QTY }))).toBe(
      'table-reference'
    );
    expect(
      refused(
        items({
          definedNames: `<definedName name="Pick"${extra}>Data!$C$3<demo:keep>0</demo:keep></definedName>`,
        }),
        sort({ column: QTY })
      )
    ).toBe('table-reference');
  });

  test('an unreadable formula cannot move to another record', () => {
    for (const f of ['C2+', 'C2+*2', 'OtherTable[[#This Row],[Qty]]'])
      expect(
        refused(
          items({ totals: (r) => c(`D${r}`, 0, { f: r === 2 ? f : `C${r}*2` }) }),
          sort({ column: QTY })
        )
      ).toBe('table-unverified');
  });

  test('hidden rows: a hidden row outside the table stays, and a hidden record moves', () => {
    const pkg = editSheet(items(), (xml) =>
      xml.replace('</sheetData>', '<row r="8" hidden="1"><c r="A8"><v>9</v></c></row></sheetData>')
    );
    const store = sorted(pkg, sort({ column: QTY }));
    const reopened = reload(store.package);
    expect(rowXml(reopened, 8)).toBe(rowXml(pkg, 8));
    // Ascending by `Qty`: records 2, 1, 3, 4. Hidden record 3 stays in row 4 as the third.
    expect(ids(reopened)).toEqual(['2', '1', '3', '4']);
    expect(rowXml(reopened, 4)).toContain('hidden="1" ht="20" customHeight="1"');
    const down = reload(sorted(pkg, sort({ column: ID, descending: true })).package);
    expect(rowXml(down, 3)).toContain('<row r="3" hidden="1" ht="20" customHeight="1">');
    expect(rowXml(down, 4)).not.toContain('hidden');
  });

  test('a record row with a cell outside the table, or in an outline group', () => {
    expect(
      refused(items({ extra: (r) => (r === 3 ? c('F3', 1) : '') }), sort({ column: QTY }))
    ).toBe('table-unverified');
    expect(
      refused(
        items({ rowAttrs: (r) => (r === 3 ? 'outlineLevel="1"' : '') }),
        sort({ column: QTY })
      )
    ).toBe('table-unverified');
  });

  test('a merged range or an array formula range in the record rows', () => {
    for (const ref of ['F3:G3', '$F$3:$G$3', 'F3:']) {
      expect(refused(items({ merges: [ref] }), sort({ column: QTY }))).toBe('table-overlap');
    }
    expect(refused(items({ merges: ['F8:G8'] }), sort({ column: QTY }))).toBe('ok');
    const array = items({
      totals: (r) => (r === 3 ? `<c r="D3"><f t="array" ref="D3">C3*2</f><v>6</v></c>` : ''),
    });
    expect(refused(array, sort({ column: QTY }))).toBe('table-overlap');
  });

  test('a rule or a hyperlink that names some of the records', () => {
    const rule = (sqref: string) =>
      items({
        afterMerges: `<conditionalFormatting sqref="${sqref}"><cfRule type="expression" priority="1"><formula>$C2&gt;4</formula></cfRule></conditionalFormatting>`,
      });
    expect(refused(rule('C3'), sort({ column: QTY }))).toBe('table-unverified');
    expect(refused(rule('C2:C5'), sort({ column: QTY }))).toBe('ok');
    const link = items({
      afterMerges: '<hyperlinks><hyperlink ref="B3" location="Other!A1"/></hyperlinks>',
    });
    expect(refused(link, sort({ column: QTY }))).toBe('table-unverified');
  });

  test('a note or a drawing of the sheet', () => {
    const comments = items({
      rels: [
        [
          'rIdC1',
          'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments',
          '../comments1.xml',
        ],
      ],
    });
    expect(refused(comments, sort({ column: QTY }))).toBe('table-unverified');
  });

  test('a reference that names some of the records', () => {
    expect(refused(items({ other: 'Data!C3' }), sort({ column: QTY }))).toBe('table-reference');
    expect(refused(items({ other: 'SUM(Data!C2:C5)' }), sort({ column: QTY }))).toBe('ok');
    expect(refused(items({ other: 'SUM(Data!C:C)' }), sort({ column: QTY }))).toBe('ok');
    expect(refused(items({ other: 'SUM(Items[Qty])' }), sort({ column: QTY }))).toBe('ok');
    const name = (text: string) =>
      items({
        definedNames: `<definedNames><definedName name="Pick">${text}</definedName></definedNames>`,
      });
    expect(refused(name('Data!$C$3'), sort({ column: QTY }))).toBe('table-reference');
    expect(refused(name('Data!$C$2:$C$5'), sort({ column: QTY }))).toBe('ok');
    expect(refused(name('D_x0061_ta!$C$3'), sort({ column: QTY }))).toBe('table-reference');
    expect(refused(name('D_x005F_x0061_ta!$C$3'), sort({ column: QTY }))).toBe('ok');
  });

  test('a sort reads escaped sheet names in formulas and preserves literal escapes', () => {
    const op = sort({ column: QTY });
    expect(refused(items({ other: 'D_x0061_ta!C3' }), op)).toBe('table-reference');
    expect(refused(items({ other: 'SUM(D_x0061_ta!C2:C5)' }), op)).toBe('ok');
    const pkg = items({
      totals: (r) => c(`D${r}`, 0, { f: `D_x0061_ta!C${r}&"_x005F_x0041_"` }),
    });
    const store = sorted(pkg, op);
    const moved = reload(store.package);
    expect(rowXml(moved, 2)).toContain('Data!C2&amp;');
    expect(rowXml(moved, 2)).toContain('_x005F_x0041_');
    expect(store.undo().ok).toBe(true);
    expect(sheetXml(store.package)).toBe(sheetXml(pkg));
  });

  test('a sort compares formula references with the decoded sheet name', () => {
    const sheetName = 'D_x0061_ta';
    const check = (other: string) =>
      refused(items({ sheetName, other }), { ...sort({ column: QTY }), sheet: sheetName });
    expect(check('Data!C3')).toBe('table-reference');
    expect(check("'data'!$C$3")).toBe('table-reference');
    expect(check('SUM(Data!C2:C5)')).toBe('ok');
    expect(check('SUM(Data:Other!C3)')).toBe('table-reference');
    expect(check('Other!C3')).toBe('ok');
  });

  test('a sort refuses sheet names that match only after decoding', () => {
    const sheetName = 'O_x0074_her';
    const op = { ...sort({ column: QTY }), sheet: sheetName };
    expect(refused(items({ sheetName }), op)).toBe('table-unverified');
  });

  test('a broken reference that could name the records refuses the sort', () => {
    // Text that does not read as a formula: the sort cannot prove that it names no record.
    expect(refused(items({ other: 'SUM(Data!C3' }), sort({ column: QTY }))).toBe('table-reference');
    // A reference across sheets that starts or ends at `Data`.
    expect(refused(items({ other: 'SUM(Data:Other!C3)' }), sort({ column: QTY }))).toBe(
      'table-reference'
    );
    // A defined name with a relative reference and no sheet (18.2.5).
    const name = (text: string) =>
      items({
        definedNames: `<definedNames><definedName name="Pick">${text}</definedName></definedNames>`,
      });
    expect(refused(name('C3'), sort({ column: QTY }))).toBe('table-reference');
    // A reference to another workbook, and a reference that is already an error, name no record.
    expect(refused(items({ other: '[1]Data!C3' }), sort({ column: QTY }))).toBe('ok');
    expect(refused(items({ other: '#REF!+1' }), sort({ column: QTY }))).toBe('ok');
  });

  test('a formula of a record that names another row, or another sheet by a relative row', () => {
    const next = items({ totals: (r) => c(`D${r}`, 0, { f: `C${r === 5 ? 2 : r + 1}*2` }) });
    expect(refused(next, sort({ column: QTY }))).toBe('table-unverified');
    const other = items({ totals: (r) => c(`D${r}`, 0, { f: `Other!A${r}` }) });
    expect(refused(other, sort({ column: QTY }))).toBe('table-unverified');
    const shared = items({
      totals: (r) =>
        r === 2
          ? `<c r="D2"><f t="shared" ref="D2:D5" si="0">C2*2</f><v>10</v></c>`
          : `<c r="D${r}"><f t="shared" si="0"/><v>0</v></c>`,
    });
    expect(refused(shared, sort({ column: QTY }))).toBe('table-unverified');
    // A shared formula whose group is its own cell would keep a stale `@ref` after the move.
    const alone = items({
      totals: (r) =>
        c(`D${r}`, 0, { f: `C${r}*2` }).replace('<f>', `<f t="shared" ref="D${r}" si="${r}">`),
    });
    expect(refused(alone, sort({ column: QTY }))).toBe('table-unverified');
  });
});
