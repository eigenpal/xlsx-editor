// The reference guard of the table edits for what a resize moves, padded column names, and the
// stored formulas of a table in Markup Compatibility content (change `workbook-table-editing`,
// task 2.1). A structured reference without a table name names the table that holds its cell, so
// a resize that moves the cell into or out of the table range (`x:table/@ref`, 18.5.1.2) refuses.
// A column name (`x:tableColumn/@name`, `ST_Xstring`, 18.5.1.3 and 22.9.2.19) can start or end
// with a space, and the formula grammar of 18.17.2 does not define the structured reference form,
// so a padded reference names either column. An `x:calculatedColumnFormula` or an
// `x:totalsRowFormula` (18.5.1.1, 18.5.1.6) in `mc:AlternateContent` (ECMA-376 Part 3, 7.5) or in
// an `mc:ProcessContent` wrapper (Part 3, 7.3) is read as a plain one.

import { describe, expect, test } from 'bun:test';
import { buildXlsx } from '../../../../../scripts/fixtures/builder.ts';
import { canonicalPackageFingerprint, readXlsx, type XlsxPackage } from '../package/package.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { WorkbookOp } from '../store/ops.ts';
import { structuredItems } from '../table-edit/structured-spec.ts';
import { fruitWorkbook, fruitXml } from './table-edit-helpers.ts';

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const select = { sheet: 'S', table: 'Fruit' } as const;
const shrinkRows: WorkbookOp = { op: 'resizeTable', ...select, ref: 'A1:B2' };
const shrinkCols: WorkbookOp = { op: 'resizeTable', ...select, ref: 'A1:A3' };
const widen: WorkbookOp = { op: 'resizeTable', ...select, ref: 'A1:C3' };
const renameQty: WorkbookOp = { op: 'renameTableColumn', ...select, column: 5, name: 'Count' };
const renameItem: WorkbookOp = { op: 'renameTableColumn', ...select, column: 1, name: 'Goods' };
const renameTable: WorkbookOp = { op: 'renameTable', ...select, name: 'Food' };

/**
 * The `Fruit` workbook with each cell of `cells` replaced by (or added as) the XML given for it, and the
 * column `Qty` named `qty` in the table part and its header cell.
 */
function book(cells: Readonly<Record<string, string>>, qty = 'Qty', table?: string): XlsxPackage {
  const wb = fruitWorkbook({ table: table ?? fruitXml().replace('name="Qty"', `name="${qty}"`) });
  const sheet = wb.sheets[0]!;
  let rows = sheet.rows.replace('>Qty<', `>${qty}<`);
  for (const [ref, xml] of Object.entries(cells)) {
    let next = rows.replace(new RegExp(`<c r="${ref}"[^>]*?(/>|>.*?</c>)`), xml);
    // A cell that the fixture does not hold goes last in its row: the column is right of the rest.
    if (next === rows) {
      const r = ref.replace(/^[A-Z]+/, '');
      next = rows.replace(new RegExp(`(<row r="${r}"[^>]*>.*?)(</row>)`), `$1${xml}$2`);
    }
    if (next === rows) throw new Error(`no row for ${ref}`);
    rows = next;
  }
  const read = readXlsx(buildXlsx({ ...wb, sheets: [{ ...sheet, rows }, ...wb.sheets.slice(1)] }));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

const formula = (ref: string, text: string, value = 1) =>
  `<c r="${ref}"><f>${text}</f><v>${value}</v></c>`;

/** The outcome of one op: `ok`, or the code and subject of the refusal, which writes nothing. */
function outcome(pkg: XlsxPackage, op: WorkbookOp): string {
  const store = new WorkbookDocumentStore(pkg);
  const before = canonicalPackageFingerprint(store.package);
  const result = store.transact([op]);
  if (result.ok) return 'ok';
  expect(canonicalPackageFingerprint(store.package)).toBe(before);
  return `${result.rejection.code} ${result.rejection.subject}`;
}

describe('a resize that moves a formula cell into or out of the table', () => {
  test('a reference without a table name in a cell that leaves the table refuses', () => {
    const cases: [string, Record<string, string>, WorkbookOp, string][] = [
      ['row shorthand', { A3: formula('A3', '[@Qty]', 5) }, shrinkRows, 'S!A3'],
      ['this row item', { A3: formula('A3', '[[#This Row],[Qty]]', 5) }, shrinkRows, 'S!A3'],
      ['removed column', { B3: formula('B3', '[@Item]', 0) }, shrinkCols, 'S!B3'],
      [
        'wrapped formula',
        {
          A3:
            `<c r="A3"><mc:AlternateContent xmlns:mc="${MC}" xmlns:fo="urn:example:opt"><mc:Choice Requires="fo"/><mc:Fallback>` +
            '<f>[@Qty]</f></mc:Fallback></mc:AlternateContent><v>5</v></c>',
        },
        shrinkRows,
        'S!A3',
      ],
      [
        // The follower A3 takes the text of its master A2 (18.3.1.40), and A3 leaves the table.
        'shared formula master',
        {
          A2: '<c r="A2"><f t="shared" ref="A2:A3" si="0">[@Qty]</f><v>3</v></c>',
          A3: '<c r="A3"><f t="shared" si="0"/><v>5</v></c>',
        },
        shrinkRows,
        'S!A3',
      ],
      [
        // A follower outside the `@ref` of its master still takes the master's text.
        'shared formula follower',
        {
          A2: '<c r="A2"><f t="shared" ref="A2" si="0">[@Qty]</f><v>3</v></c>',
          A3: '<c r="A3"><f t="shared" si="0"/><v>5</v></c>',
        },
        shrinkRows,
        'S!A3',
      ],
    ];
    for (const [label, cells, op, subject] of cases)
      expect([label, outcome(book(cells), op)]).toEqual([label, `table-reference ${subject}`]);
  });

  test('a reference without a table name in a cell that enters the table refuses', () => {
    expect(outcome(book({ C2: formula('C2', '[@Qty]') }), widen)).toBe('table-reference S!C2');
  });

  test('a this row item with the table name on a row that the resize removes refuses', () => {
    expect(outcome(book({ D3: formula('D3', 'Fruit[@Qty]') }), shrinkRows)).toBe(
      'table-reference S!D3'
    );
    expect(outcome(book({ D3: formula('D3', 'Fruit[[#This Row],[Qty]]') }), shrinkRows)).toBe(
      'table-reference S!D3'
    );
  });

  test('the controls: kept cells, plain references, and whole columns are accepted', () => {
    const cases: [string, Record<string, string>, WorkbookOp][] = [
      ['a kept row', { A2: formula('A2', '[@Qty]', 3) }, shrinkRows],
      ['a plain reference', { A3: formula('A3', 'B3', 5) }, shrinkRows],
      ['a kept column', { A3: formula('A3', '[@Item]', 0) }, shrinkCols],
      ['this row on a kept row', { D2: formula('D2', 'Fruit[@Qty]') }, shrinkRows],
      ['a whole column', { D2: formula('D2', 'SUM(Fruit[Qty])') }, shrinkRows],
      ['a name with the table name in a new cell', { C2: formula('C2', 'Fruit[@Qty]') }, widen],
      [
        'a shared formula that stays',
        {
          A2: '<c r="A2"><f t="shared" ref="A2:A2" si="0">[@Qty]</f><v>3</v></c>',
        },
        shrinkRows,
      ],
    ];
    for (const [label, cells, op] of cases)
      expect([label, outcome(book(cells), op)]).toEqual([label, 'ok']);
  });
});

describe('padded column names', () => {
  test('the reader keeps the name as written when it is padded', () => {
    expect(structuredItems('[ Qty ]')).toEqual([{ kind: 'column', name: 'Qty', padded: ' Qty ' }]);
    expect(structuredItems('[[ Qty ]]')).toEqual([
      { kind: 'column', name: 'Qty', padded: ' Qty ' },
    ]);
    expect(structuredItems('[@ Qty ]')).toEqual([
      { kind: 'special', name: '#THIS ROW' },
      { kind: 'column', name: 'Qty', padded: ' Qty ' },
    ]);
    expect(structuredItems('[[ A]:[B ]]')).toEqual([
      { kind: 'range', from: 'A', to: 'B', fromPadded: ' A', toPadded: 'B ' },
    ]);
    expect(structuredItems('[Qty]')).toEqual([{ kind: 'column', name: 'Qty' }]);
  });

  test('a padded reference refuses an edit of the padded or the trimmed column', () => {
    const cases: [string, string, string, WorkbookOp][] = [
      ['padded column, padded reference', ' Qty ', 'SUM(Fruit[ Qty ])', renameQty],
      ['padded column, bracketed padded reference', ' Qty ', 'SUM(Fruit[[ Qty ]])', renameQty],
      ['trimmed column, padded reference', 'Qty', 'SUM(Fruit[ Qty ])', renameQty],
      ['padded column, removed by a resize', ' Qty ', 'SUM(Fruit[ Qty ])', shrinkCols],
      ['padded column, padded range end', ' Qty ', 'SUM(Fruit[[Item]:[ Qty ]])', renameQty],
    ];
    for (const [label, qty, text, op] of cases)
      expect([label, outcome(book({ D1: formula('D1', text, 8) }, qty), op)]).toEqual([
        label,
        'table-reference S!D1',
      ]);
  });

  test('the controls: a padded reference to another column, and an unrelated column', () => {
    expect(outcome(book({ D1: formula('D1', 'SUM(Fruit[Item])', 8) }, ' Qty '), renameQty)).toBe(
      'ok'
    );
    expect(outcome(book({ D1: formula('D1', 'SUM(Fruit[ Qty ])', 8) }, ' Qty '), renameItem)).toBe(
      'ok'
    );
  });
});

describe('the stored formulas of a table column in Markup Compatibility content', () => {
  const wrappers: [string, (s: string) => string][] = [
    ['plain', (s) => s],
    [
      'process content',
      (s) =>
        `<add:wrapper xmlns:mc="${MC}" xmlns:add="urn:example:added" mc:Ignorable="add" ` +
        `mc:ProcessContent="add:wrapper">${s}</add:wrapper>`,
    ],
    [
      'alternate content',
      (s) =>
        `<mc:AlternateContent xmlns:mc="${MC}" xmlns:fo="urn:example:opt">` +
        `<mc:Choice Requires="fo">${s}</mc:Choice><mc:Fallback>${s}</mc:Fallback></mc:AlternateContent>`,
    ],
  ];
  const tableWith = (wrap: (s: string) => string, element: string, text: string) =>
    fruitXml().replace(
      '<tableColumn id="5" name="Qty"/>',
      `<tableColumn id="5" name="Qty">${wrap(`<${element}>${text}</${element}>`)}</tableColumn>`
    );

  test('a formula that names the table refuses a rename of the table or of its column', () => {
    for (const [kind, wrap] of wrappers)
      for (const element of ['calculatedColumnFormula', 'totalsRowFormula'])
        for (const op of [renameTable, renameItem]) {
          const pkg = book({}, 'Qty', tableWith(wrap, element, 'COUNTA(Fruit[Item])'));
          const got = outcome(pkg, op);
          expect([kind, element, op.op, got.split(' ')[0]]).toEqual([
            kind,
            element,
            op.op,
            'table-reference',
          ]);
        }
  });

  test('the control: a wrapped formula that names no table refuses nothing', () => {
    for (const [kind, wrap] of wrappers.slice(1)) {
      const pkg = book({}, 'Qty', tableWith(wrap, 'calculatedColumnFormula', 'B2*2'));
      expect([kind, outcome(pkg, renameTable), outcome(pkg, renameItem)]).toEqual([
        kind,
        'ok',
        'ok',
      ]);
    }
  });
});
