// Row inserts and deletes on a worksheet with a filter (design D4, "Sheet filter"). Expected
// ranges and cells are literals, written from the rules in `structure/filter-records.ts`, not
// computed from the store.
//
// Elements (ECMA-376 Part 1): `x:autoFilter` (`CT_AutoFilter`, 18.3.1.2), `x:filterColumn`
// (`CT_FilterColumn`, 18.3.2.7), `x:sortState` (`CT_SortState`, 18.3.1.92), `x:row/@hidden`
// (`CT_Row`, 18.3.1.73), `x:c/@s` (`CT_Cell`, 18.3.1.4), and the defined name
// `_xlnm._FilterDatabase` (`CT_DefinedName`, 18.2.5).

import { describe, expect, test } from 'bun:test';
import { unzipSync, zipSync } from 'fflate';
import { c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import { attr, child, children, textOf } from '../package/query.ts';
import { readXlsx, type XlsxPackage } from '../package/package.ts';
import type { Attr, Element } from '../package/tree.ts';
import { saveXlsx } from '../package-write/save.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { WorkbookOp } from '../store/ops.ts';
import { moveWorkTestRecorder } from '../structure/move-work.ts';
import { columnStructureBlocker, structureBlocker } from '../structure/structure.ts';
import { workProbeTestRecorder } from '../work-probe.ts';
import { cell, definedNames, formulaOf, op, sheetRoot, storeOf } from './structure-helpers.ts';

/** A payments list: a header, and one record for each payment, with a date and a money format. */
const payment = (r: number, id: string, amount: number, attrs = '') =>
  row(r, [c(`A${r}`, 46350 + r, { s: 1 }), c(`B${r}`, id), c(`C${r}`, amount, { s: 2 })], attrs);
const HEADER = row(1, [
  c('A1', 'Date', { s: 3 }),
  c('B1', 'Payment', { s: 3 }),
  c('C1', 'Amount', { s: 3 }),
]);
const RECORDS =
  payment(2, 'P-1', 150) + payment(3, 'P-2', 37.5) + payment(4, 'P-3', 100) + payment(5, 'P-4', 81);

const xf = (n: number) =>
  `<xf numFmtId="${n}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`;

interface Book extends Partial<FixtureSheet> {
  /** The whole `x:autoFilter`, or its content. */
  readonly filter?: string;
  readonly criteria?: string;
  readonly records?: string;
  /** Formulas of `Report!A1`, `A2`, and so on. */
  readonly report?: readonly string[];
  readonly names?: string;
}

function list(o: Book = {}): WorkbookDocumentStore {
  const { filter, criteria = '', records = RECORDS, report = [], names = '', ...sheet } = o;
  return storeOf({
    sheets: [
      {
        name: 'Bank',
        rows: HEADER + records,
        beforeMerges: filter ?? `<autoFilter ref="A1:C5">${criteria}</autoFilter>`,
        ...sheet,
      },
      {
        name: 'Report',
        rows: report.map((f, i) => row(i + 1, [c(`A${i + 1}`, 1, { f })])).join(''),
      },
    ],
    styles: { cellXfs: [xf(14), xf(4), xf(49), xf(10)] },
    definedNames: `<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Bank!$A$1:$C$5</definedName>${names}`,
  });
}

const filterOf = (pkg: XlsxPackage) => attr(child(sheetRoot(pkg, 'Bank'), 'x:autoFilter'), 'ref');
const nameOf = (pkg: XlsxPackage) => definedNames(pkg)['_xlnm._FilterDatabase'];
const rowsOf = (pkg: XlsxPackage) =>
  children(child(sheetRoot(pkg, 'Bank'), 'x:sheetData'), 'x:row');
/** Each row as `number: cells`, with a cell as `value|format`; a hidden row has a `~`. */
const grid = (pkg: XlsxPackage) =>
  rowsOf(pkg).map((r) => {
    const cells = children(r, 'x:c').map((el) => {
      const v = child(el, 'x:v') ?? child(child(el, 'x:is'), 'x:t');
      return `${attr(el, 'r')}=${v ? textOf(v) : ''}|${attr(el, 's') ?? '0'}`;
    });
    return `${attr(r, 'hidden') === '1' ? '~' : ''}${attr(r, 'r')}: ${cells.join(' ')}`;
  });

const insert = (at: number, count = 1) => op('insertRows', 'Bank', at, count);
const remove = (at: number, count = 1) => op('deleteRows', 'Bank', at, count);

/** The rejection of an edit, which must leave the workbook and the history as they were. */
function refused(store: WorkbookDocumentStore, edit: WorkbookOp) {
  const before = store.package;
  const r = store.transact([edit]);
  if (r.ok) return null;
  expect(store.package).toBe(before);
  expect([store.canUndo, store.canRedo]).toEqual([false, false]);
  return r.rejection;
}
const code = (store: WorkbookDocumentStore, edit: WorkbookOp) => refused(store, edit)?.code ?? 'ok';

function reopened(store: WorkbookDocumentStore) {
  const bytes = saveXlsx(store.saveCopy());
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return { bytes, pkg: read.pkg };
}

const R1 = '1: A1=Date|3 B1=Payment|3 C1=Amount|3';

describe('an insert on a sheet with a filter', () => {
  test('inside the records, the range grows and the record keeps the formats above it', () => {
    const store = list();
    expect(store.transact([insert(4)]).ok).toBe(true);
    expect([filterOf(store.package), nameOf(store.package)]).toEqual(['A1:C6', 'Bank!$A$1:$C$6']);
    expect(grid(store.package)).toEqual([
      R1,
      '2: A2=46352|1 B2=P-1|0 C2=150|2',
      '3: A3=46353|1 B3=P-2|0 C3=37.5|2',
      '4: A4=|1 C4=|2',
      '5: A5=46354|1 B5=P-3|0 C5=100|2',
      '6: A6=46355|1 B6=P-4|0 C6=81|2',
    ]);
  });

  test('at the first record, the formats come from the record below, not from the header', () => {
    const store = list();
    expect(store.transact([insert(2)]).ok).toBe(true);
    expect([filterOf(store.package), nameOf(store.package)]).toEqual(['A1:C6', 'Bank!$A$1:$C$6']);
    expect(grid(store.package).slice(0, 3)).toEqual([
      R1,
      '2: A2=|1 C2=|2',
      '3: A3=46352|1 B3=P-1|0 C3=150|2',
    ]);
  });

  test('at the last record, the range grows; below it, the new row stays outside', () => {
    const last = list();
    expect(last.transact([insert(5)]).ok).toBe(true);
    expect(filterOf(last.package)).toBe('A1:C6');
    const below = list({ records: RECORDS + row(8, [c('A8', 'Note')]) });
    const filter = child(sheetRoot(below.package, 'Bank'), 'x:autoFilter');
    expect(below.transact([insert(6, 3)]).ok).toBe(true);
    expect([filterOf(below.package), nameOf(below.package)]).toEqual(['A1:C5', 'Bank!$A$1:$C$5']);
    expect(child(sheetRoot(below.package, 'Bank'), 'x:autoFilter')).toBe(filter!);
    // The new rows are plain: they take no record format.
    expect(grid(below.package).slice(5)).toEqual(['11: A11=Note|0']);
  });

  test('at the header row, the whole list moves, by any count', () => {
    const store = list();
    expect(store.transact([insert(1, 3)]).ok).toBe(true);
    expect([filterOf(store.package), nameOf(store.package)]).toEqual(['A4:C8', 'Bank!$A$4:$C$8']);
    expect(grid(store.package)[0]).toBe('4: A4=Date|3 B4=Payment|3 C4=Amount|3');
  });

  test('formats come only from the columns of the filter, and never a value or a formula', () => {
    const wide = row(2, [
      c('A2', 1, { s: 1 }),
      c('B2', 2, { f: 'A2*2', s: 2 }),
      c('C2', 3),
      c('E2', 9, { s: 4 }),
    ]);
    const store = list({
      records: wide + payment(3, 'P-2', 5),
      // The column gives format 2 to B and C, so only a cell that differs from it is written.
      cols: '<cols><col min="2" max="3" width="10" style="2" customWidth="1"/></cols>',
      filter: '<autoFilter ref="A1:C3"/>',
    });
    expect(store.transact([insert(3)]).ok).toBe(true);
    expect(grid(store.package)[2]).toBe('3: A3=|1 C3=|0');
    expect(formulaOf(store.package, 'Bank', 'B3')).toBeUndefined();
  });

  test('a record that the file does not store gives no format', () => {
    const store = list({ records: payment(2, 'P-1', 1) + payment(5, 'P-4', 4) });
    expect(store.transact([insert(4)]).ok).toBe(true);
    expect(grid(store.package).map((r) => r.split(':')[0])).toEqual(['1', '2', '6']);
    expect(filterOf(store.package)).toBe('A1:C6');
  });

  test('more than one row inside the records is refused', () => {
    expect(refused(list(), insert(3, 2))).toMatchObject({
      code: 'filter-row-count',
      subject: 'Bank!A1:C5',
    });
  });

  test('a range that ends at the last row of the grid is refused, not cut', () => {
    const store = list({ filter: '<autoFilter ref="A1:C1048576"/>' });
    expect(refused(store, insert(3))).toMatchObject({
      code: 'grid-full',
      about: { kind: 'filter', name: 'Bank' },
    });
  });
});

describe('a delete on a sheet with a filter', () => {
  test('of one record, the range shrinks and every other record stays', () => {
    const store = list();
    expect(store.transact([remove(3)]).ok).toBe(true);
    expect([filterOf(store.package), nameOf(store.package)]).toEqual(['A1:C4', 'Bank!$A$1:$C$4']);
    expect(grid(store.package)).toEqual([
      R1,
      '2: A2=46352|1 B2=P-1|0 C2=150|2',
      '3: A3=46354|1 B3=P-3|0 C3=100|2',
      '4: A4=46355|1 B4=P-4|0 C4=81|2',
    ]);
  });

  test('of the first and of the bottom record', () => {
    for (const [at, first] of [
      [2, 'P-2'],
      [5, 'P-1'],
    ] as const) {
      const store = list();
      expect(store.transact([remove(at)]).ok).toBe(true);
      expect(filterOf(store.package)).toBe('A1:C4');
      expect(grid(store.package)[1]).toContain(`B2=${first}|0`);
    }
  });

  test('of rows outside the list is a plain delete', () => {
    const above = storeOf({
      sheets: [
        {
          name: 'Bank',
          rows: row(1, [c('A1', 'Title')]) + row(4, [c('A4', 'Date')]) + row(5, [c('A5', 1)]),
          beforeMerges: '<autoFilter ref="A4:B6"/>',
        },
      ],
    });
    expect(above.transact([remove(2, 2)]).ok).toBe(true);
    expect(filterOf(above.package)).toBe('A2:B4');
    const below = list({ records: RECORDS + row(8, [c('A8', 'Note')]) });
    expect(below.transact([remove(6, 2)]).ok).toBe(true);
    expect(filterOf(below.package)).toBe('A1:C5');
    expect(grid(below.package)[5]).toBe('6: A6=Note|0');
  });

  test('of the header row is refused, alone or with records or rows above it', () => {
    for (const edit of [remove(1), remove(1, 2), remove(1, 5), remove(1, 9)])
      expect(code(list(), edit)).toBe('filter-header');
    const low = list({ filter: '<autoFilter ref="A3:C5"/>' });
    expect(code(low, remove(2, 2))).toBe('filter-header');
  });

  test('of every record is refused, and so is the only record', () => {
    for (const edit of [remove(2, 4), remove(2, 7)])
      expect(code(list(), edit)).toBe('filter-last-record');
    const one = list({ records: payment(2, 'P-1', 1), filter: '<autoFilter ref="A1:C2"/>' });
    expect(code(one, remove(2))).toBe('filter-last-record');
    // The last record can also be the end of a sequence of deletes.
    const store = list();
    for (let i = 0; i < 3; i += 1) expect(store.transact([remove(2)]).ok).toBe(true);
    const before = store.package;
    const r = store.transact([remove(2)]);
    expect(r.ok ? 'ok' : r.rejection.code).toBe('filter-last-record');
    expect(store.package).toBe(before);
    expect(filterOf(before)).toBe('A1:C2');
  });

  test('of several records is refused, also when the rows go past the list', () => {
    expect(code(list(), remove(3, 2))).toBe('filter-row-count');
    expect(code(list(), remove(5, 3))).toBe('filter-row-count');
  });
});

describe('hidden records', () => {
  const criteria =
    '<filterColumn colId="1"><filters><filter val="P-1"/><filter val="P-4"/></filters></filterColumn>';
  const hidden = (attrs = 'hidden="1"', o: Book = {}) =>
    list({
      criteria,
      records:
        payment(2, 'P-1', 150) +
        payment(3, 'P-2', 37.5, attrs) +
        payment(4, 'P-3', 100, attrs) +
        payment(5, 'P-4', 81),
      ...o,
    });

  test('a delete of a hidden record is refused, however the file hides the row', () => {
    for (const attrs of [
      'hidden="1"',
      'hidden="true"',
      'hidden="maybe"',
      'ht="0" customHeight="1"',
    ])
      for (const at of [3, 4])
        expect([attrs, code(hidden(attrs), remove(at))]).toEqual([attrs, 'filter-hidden-record']);
    expect(code(hidden('hidden="0"'), remove(3))).toBe('ok');
    // A selection over the hidden records never deletes them.
    expect(code(hidden(), remove(2, 4))).toBe('filter-last-record');
    expect(code(hidden(), remove(3, 3))).toBe('filter-row-count');
  });

  test('an insert and a delete keep the criteria, the flags, and the hidden records', () => {
    const store = hidden();
    const flags = (pkg: XlsxPackage): (Attr | undefined)[] =>
      rowsOf(pkg).map((r) => r.attrs.find((a) => a.local === 'hidden'));
    const [, , flagA, flagB] = flags(store.package);
    const columns = child(sheetRoot(store.package, 'Bank'), 'x:autoFilter')!.children;
    expect(store.transact([insert(5)]).ok).toBe(true);
    expect(grid(store.package)).toEqual([
      R1,
      '2: A2=46352|1 B2=P-1|0 C2=150|2',
      '~3: A3=46353|1 B3=P-2|0 C3=37.5|2',
      '~4: A4=46354|1 B4=P-3|0 C4=100|2',
      '5: A5=|1 C5=|2',
      '6: A6=46355|1 B6=P-4|0 C6=81|2',
    ]);
    expect(store.transact([remove(2)]).ok).toBe(true);
    expect(filterOf(store.package)).toBe('A1:C5');
    expect(grid(store.package).slice(1, 3)).toEqual([
      '~2: A2=46353|1 B2=P-2|0 C2=37.5|2',
      '~3: A3=46354|1 B3=P-3|0 C3=100|2',
    ]);
    // The same attribute objects: a reader that marks a row by its flag still finds it.
    expect(flags(store.package).slice(1, 3)).toEqual([flagA, flagB]);
    expect(flags(store.package)[1]).toBe(flagA!);
    expect(child(sheetRoot(store.package, 'Bank'), 'x:autoFilter')!.children).toBe(columns);
  });

  test('a sheet that hides its default rows refuses an edit of a record', () => {
    const formatPr = (attrs: string) => {
      const store = list();
      const text = `<sheetFormatPr defaultRowHeight="15" ${attrs}/>`;
      return withSheetText(store, (xml) => xml.replace(/<sheetFormatPr[^>]*\/>/, text));
    };
    expect(refused(formatPr('zeroHeight="1"'), insert(3))).toMatchObject({
      code: 'structure-blocked',
      about: { kind: 'filter', name: 'Bank' },
    });
    expect(code(formatPr('zeroHeight="0"'), insert(3))).toBe('ok');
  });
});

/** The store of the saved copy of `store` with the text of its first worksheet changed. */
function withSheetText(store: WorkbookDocumentStore, change: (xml: string) => string) {
  const name = '/xl/worksheets/sheet1.xml';
  const files = new Map<string, Uint8Array>();
  for (const [k, v] of Object.entries(unzipSync(saveXlsx(store.package)))) files.set(k, v);
  const before = new TextDecoder().decode(files.get(name.slice(1))!);
  const after = change(before);
  expect(after).not.toBe(before);
  files.set(name.slice(1), new TextEncoder().encode(after));
  const read = readXlsx(zipSync(Object.fromEntries(files)));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return new WorkbookDocumentStore(read.pkg);
}

describe('references into the records', () => {
  const cellRefused = (name: string, code: string) => ({ code, about: { kind: 'cell', name } });

  test('a reference to the deleted record refuses the delete and names the formula', () => {
    for (const f of ['Bank!C3', 'SUM(Bank!A3:C3)', 'Bank!$C$3:Bank!$C$3', 'SUM(Bank!3:3)'])
      expect(refused(list({ report: ['1', f] }), remove(3))).toMatchObject(
        cellRefused('Report!A2', 'filter-record-used')
      );
    // The other records, and the cells of the row outside the filter, follow the general rule.
    const other = list({
      report: ['Bank!C2+Bank!C4', 'Bank!F3', 'SUM(Bank!C2:C5)', 'SUM(Bank!C:C)'],
    });
    expect(other.transact([remove(3)]).ok).toBe(true);
    expect(['A1', 'A2', 'A3', 'A4'].map((r) => formulaOf(other.package, 'Report', r))).toEqual([
      'Bank!C2+Bank!C3',
      'Bank!#REF!',
      'SUM(Bank!C2:C4)',
      'SUM(Bank!C:C)',
    ]);
  });

  test('a formula of the deleted record goes with it', () => {
    const own = (r: number, f: string) =>
      row(r, [c(`A${r}`, 1), c(`B${r}`, 2), c(`C${r}`, 2, { f })]);
    const store = list({ records: [2, 3, 4, 5].map((r) => own(r, `A${r}*B${r}`)).join('') });
    expect(store.transact([remove(3)]).ok).toBe(true);
    expect(formulaOf(store.package, 'Bank', 'C3')).toBe('A3*B3');
    // A running balance reads the record above, so a delete in the middle would break it.
    const balance = list({
      records: own(2, 'B2') + own(3, 'C2+B3') + own(4, 'C3+B4') + own(5, 'C4+B5'),
    });
    expect(refused(balance, remove(3))).toMatchObject(cellRefused('Bank!C4', 'filter-record-used'));
    expect(balance.transact([remove(5)]).ok).toBe(true);
  });

  test('a shared formula loses its master record and keeps the others', () => {
    const shared = (r: number, attrs: string, f = '') =>
      row(r, [c(`A${r}`, 1), `<c r="C${r}"><f t="shared" si="0"${attrs}>${f}</f><v>2</v></c>`]);
    const store = list({
      records: shared(2, ' ref="C2:C5"', 'A2*2') + shared(3, '') + shared(4, '') + shared(5, ''),
    });
    expect(store.transact([remove(2)]).ok).toBe(true);
    expect(['C2', 'C3', 'C4'].map((r) => formulaOf(store.package, 'Bank', r))).toEqual([
      'A2*2',
      'A3*2',
      'A4*2',
    ]);
  });

  test('a total from the first record refuses an insert there, which would leave the record out', () => {
    for (const f of [
      'SUM(Bank!C2:C5)',
      'SUM(Bank!$C$2:Bank!$C$5)',
      'SUM(Bank!2:5)',
      'SUM(Bank!C2:INDEX(Bank!C:C,5))',
    ])
      expect(refused(list({ report: [f] }), insert(2))).toMatchObject(
        cellRefused('Report!A1', 'filter-range-start')
      );
    const total = list({ report: ['SUM(Bank!C2:C5)', 'SUM(Bank!C1:C5)', 'Bank!C2'] });
    expect(total.transact([insert(3)]).ok).toBe(true);
    expect(['A1', 'A2', 'A3'].map((r) => formulaOf(total.package, 'Report', r))).toEqual([
      'SUM(Bank!C2:C6)',
      'SUM(Bank!C1:C6)',
      'Bank!C2',
    ]);
    // One record, and a range outside the filter columns, move with their cells.
    const moved = list({ report: ['SUM(Bank!A2:C2)', 'SUM(Bank!E2:E5)', 'SUM(Bank!C1:C5)'] });
    expect(moved.transact([insert(2)]).ok).toBe(true);
    expect(['A1', 'A2', 'A3'].map((r) => formulaOf(moved.package, 'Report', r))).toEqual([
      'SUM(Bank!A3:C3)',
      'SUM(Bank!E3:E6)',
      'SUM(Bank!C1:C6)',
    ]);
  });

  test('a defined name of the records follows the same rules', () => {
    const names = '<definedName name="Paid">Bank!$C$2:$C$5</definedName>';
    expect(refused(list({ names }), insert(2))).toMatchObject({
      code: 'filter-range-start',
      about: { kind: 'defined-name', name: 'Paid' },
    });
    const store = list({ names });
    expect(store.transact([insert(4), remove(2)]).ok).toBe(true);
    expect(definedNames(store.package)['Paid']).toBe('Bank!$C$2:$C$5');
  });

  test('an old filter name moves with its cells, and a name of the user keeps the check', () => {
    // The file holds the range of an earlier filter, A1:C3, in the name that no user sees.
    const stale = (name: string) =>
      storeOf({
        sheets: [
          { name: 'Bank', rows: HEADER + RECORDS, beforeMerges: '<autoFilter ref="A1:C5"/>' },
        ],
        definedNames: `<definedName name="${name}" localSheetId="0" hidden="1">Bank!$A$1:$C$3</definedName>`,
      });
    const store = stale('_xlnm._FilterDatabase');
    expect(store.transact([insert(4)]).ok).toBe(true);
    expect([filterOf(store.package), nameOf(store.package)]).toEqual(['A1:C6', 'Bank!$A$1:$C$3']);
    const inside = stale('_xlnm._FilterDatabase');
    expect(inside.transact([insert(3)]).ok).toBe(true);
    expect(nameOf(inside.package)).toBe('Bank!$A$1:$C$4');
    expect(code(stale('Paid'), insert(4))).toBe('filter-range-end');
    expect(code(stale('_xlnm.Print_Area'), insert(4))).toBe('filter-range-end');
  });

  test('text that the store cannot read refuses, as on every sheet', () => {
    expect(refused(list({ report: ['SUM(Bank!C2'] }), remove(3))?.code).toBe('structure-blocked');
  });
});

describe('filters and sheets that the store does not edit', () => {
  const ext = '<extLst><ext uri="{00000000-0000-0000-0000-000000000001}"/></extLst>';
  const bad: readonly (readonly [string, string])[] = [
    ['no range', '<autoFilter/>'],
    ['an empty range', '<autoFilter ref=""/>'],
    ['two areas', '<autoFilter ref="A1:C5 E1:F5"/>'],
    ['whole columns', '<autoFilter ref="A:C"/>'],
    ['a range past the grid', '<autoFilter ref="A1:C1048577"/>'],
    ['two filters', '<autoFilter ref="A1:C5"/><autoFilter ref="A1:C5"/>'],
    [
      'a sort state',
      '<autoFilter ref="A1:C5"><sortState ref="A2:C5"><sortCondition ref="A2:A5"/></sortState></autoFilter>',
    ],
    ['an extension list', `<autoFilter ref="A1:C5">${ext}</autoFilter>`],
    [
      'an extension list in a column',
      `<autoFilter ref="A1:C5"><filterColumn colId="0">${ext}</filterColumn></autoFilter>`,
    ],
    [
      'content in another namespace',
      '<autoFilter ref="A1:C5"><z:any xmlns:z="urn:example:z"/></autoFilter>',
    ],
    [
      'nested content in another namespace',
      '<autoFilter ref="A1:C5"><filterColumn colId="0"><filters><z:any xmlns:z="urn:example:z"/></filters></filterColumn></autoFilter>',
    ],
    ['an unknown attribute', '<autoFilter ref="A1:C5" other="A9"/>'],
    [
      'a column outside the range',
      '<autoFilter ref="A1:C5"><filterColumn colId="3"/></autoFilter>',
    ],
    [
      'a column that does not read',
      '<autoFilter ref="A1:C5"><filterColumn colId="x"/></autoFilter>',
    ],
  ];
  for (const [what, filter] of bad)
    test(`${what} refuses every structural edit, also far from the list`, () => {
      for (const edit of [insert(3), remove(3), insert(900), op('insertColumns', 'Bank', 9)])
        expect(refused(list({ filter }), edit)).toMatchObject({
          code: 'structure-blocked',
          subject: 'x:autoFilter (/xl/worksheets/sheet1.xml)',
          about: { kind: 'filter', name: 'Bank' },
        });
      expect(structureBlocker(list({ filter }).package, 'Bank')?.about?.kind).toBe('filter');
    });

  test('other content of the sheet still refuses, inside the list and outside it', () => {
    const cases: readonly (readonly [Book, string])[] = [
      [
        {
          afterMerges:
            '<dataValidations count="1"><dataValidation type="whole" sqref="C2:C5"><formula1>1</formula1></dataValidation></dataValidations>',
        },
        'data-validation',
      ],
      [
        {
          afterMerges:
            '<conditionalFormatting sqref="C2:C5"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>2</formula></cfRule></conditionalFormatting>',
        },
        'conditional-formatting',
      ],
      [
        {
          filter:
            '<autoFilter ref="A1:C5"/><sortState ref="A2:C5"><sortCondition ref="A2:A5"/></sortState>',
        },
        'filter',
      ],
      [
        {
          filter:
            '<protectedRanges><protectedRange sqref="C2" name="p"/></protectedRanges><autoFilter ref="A1:C5"/>',
        },
        'sheet-content',
      ],
      [{ afterPageSetup: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' }, 'table'],
    ];
    for (const [book, kind] of cases)
      for (const edit of [insert(3), remove(3), insert(900)])
        expect(refused(list(book), edit)).toMatchObject({
          code: 'structure-blocked',
          about: { kind },
        });
  });

  test('columns keep their refusal, and only that is a column refusal', () => {
    for (const name of ['insertColumns', 'deleteColumns'] as const)
      for (const at of [1, 2, 9])
        expect(refused(list(), op(name, 'Bank', at))).toMatchObject({
          code: 'structure-blocked',
          about: { kind: 'filter', name: 'Bank' },
        });
    const pkg = list().package;
    expect(structureBlocker(pkg, 'Bank')).toBeUndefined();
    expect(columnStructureBlocker(pkg, 'Bank')?.about).toEqual({ kind: 'filter', name: 'Bank' });
    expect(columnStructureBlocker(pkg, 'Report')).toBeUndefined();
    expect(columnStructureBlocker(pkg, 'None')?.code).toBe('unknown-sheet');
  });

  test('a protected sheet keeps its records, also when it allows row edits', () => {
    const locks = '<sheetProtection sheet="1" insertRows="0" deleteRows="0"/>';
    const store = () => list({ filter: `${locks}<autoFilter ref="A1:C5"/>` });
    for (const edit of [insert(3), remove(3)])
      expect(refused(store(), edit)).toMatchObject({
        code: 'filter-protected',
        subject: 'Bank!A1:C5',
      });
    const outside = store();
    expect(outside.transact([insert(6)]).ok).toBe(true);
    expect(filterOf(outside.package)).toBe('A1:C5');
  });

  test('a merged range that joins two records refuses; one inside a record does not', () => {
    const merged = (...merges: string[]) => list({ merges });
    for (const edit of [insert(4), remove(3), remove(4)])
      expect(refused(merged('C3:C4'), edit)).toMatchObject({
        code: 'structure-blocked',
        about: { kind: 'merged-range', name: 'Bank!C3:C4' },
      });
    expect(code(merged('C3:C4'), insert(3))).toBe('ok');
    expect(code(merged('B3:C3'), remove(3))).toBe('ok');
    // Outside the filter columns, a merged range follows the general rule.
    expect(code(merged('E3:E4'), remove(3))).toBe('ok');
  });
});

describe('history and save', () => {
  const edits: readonly (readonly [string, WorkbookOp, string])[] = [
    ['an insert', insert(4), 'A1:C6'],
    ['an insert at the first record', insert(2), 'A1:C6'],
    ['a delete', remove(3), 'A1:C4'],
  ];
  for (const [what, edit, range] of edits)
    test(`${what}: undo restores the parts, and redo saves the same bytes`, () => {
      const store = list({ report: ['SUM(Bank!C1:C5)'] });
      const original = store.package;
      expect(store.transact([edit]).ok).toBe(true);
      const saved = reopened(store);
      expect([filterOf(saved.pkg), grid(saved.pkg)]).toEqual([range, grid(store.package)]);
      expect(nameOf(saved.pkg)).toBe(`Bank!$A$1:$C$${range.slice(-1)}`);
      expect(store.undo().ok).toBe(true);
      expect(store.canUndo).toBe(false);
      // The workbook part keeps the stale flag that the edit set; every other part is the original.
      for (const [name, part] of original.parts)
        if (name !== '/xl/workbook.xml') expect(store.package.parts.get(name)).toBe(part);
      expect(nameOf(store.package)).toBe('Bank!$A$1:$C$5');
      expect(store.redo().ok).toBe(true);
      expect(reopened(store).bytes).toEqual(saved.bytes);
    });

  test('a new record takes values and a second record', () => {
    const store = list();
    expect(
      store.transact([
        insert(4),
        { op: 'setCellValue', sheet: 'Bank', ref: 'C4', value: { type: 'number', value: 250 } },
        insert(4),
      ]).ok
    ).toBe(true);
    const { pkg } = reopened(store);
    expect(grid(pkg).slice(3, 5)).toEqual(['4: A4=|1 C4=|2', '5: A5=|1 C5=250|2']);
    expect(filterOf(pkg)).toBe('A1:C7');
  });
});

describe('the cost of a record edit', () => {
  const moves = moveWorkTestRecorder();
  const probe = workProbeTestRecorder();
  const work = (store: WorkbookDocumentStore, edit: WorkbookOp) => {
    moves.reset();
    probe.reset();
    expect(store.transact([edit]).ok).toBe(true);
    return [moves.snapshot(), probe.snapshot()];
  };

  test('it does not grow with the rows and columns that the range names', () => {
    const wide = () => list({ filter: '<autoFilter ref="A1:XFD1000000"/>' });
    for (const edit of [insert(4), remove(3)]) {
      expect(work(wide(), edit)).toEqual(work(list(), edit));
    }
    const store = wide();
    expect(store.transact([insert(4)]).ok).toBe(true);
    expect(filterOf(store.package)).toBe('A1:XFD1000001');
    expect(rowsOf(store.package).length).toBe(6);
    expect(children(rowsOf(store.package)[3], 'x:c').length).toBe(2);
  });

  test('the check of an unchanged filter reads its criteria once', () => {
    let reads = 0;
    const criteria = Array.from({ length: 500 }, (_, i) => `<filter val="${i}"/>`).join('');
    const store = list({
      criteria: `<filterColumn colId="0"><filters>${criteria}</filters></filterColumn>`,
    });
    const filter = child(sheetRoot(store.package, 'Bank'), 'x:autoFilter')! as Element;
    const values = child(child(filter, 'x:filterColumn'), 'x:filters')! as { children: unknown };
    const kept = values.children;
    Object.defineProperty(values, 'children', {
      get: () => ((reads += 1), kept),
    });
    structureBlocker(store.package, 'Bank');
    const first = reads;
    expect(first).toBeGreaterThan(0);
    for (let i = 0; i < 3; i += 1) {
      const value = { type: 'number', value: i } as const;
      expect(store.transact([{ op: 'setCellValue', sheet: 'Bank', ref: 'C3', value }]).ok).toBe(
        true
      );
      reads = 0;
      structureBlocker(store.package, 'Bank');
      expect(reads).toBe(0);
    }
    expect(cell(store.package, 'Bank', 'C3')).toBeDefined();
  });
});
