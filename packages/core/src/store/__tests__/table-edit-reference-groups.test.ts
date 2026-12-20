// The reference guard of the table edits for formula groups, wrapped cell formulas, row references
// on any sheet, escaped formula text and conditional formatting thresholds (change
// `workbook-table-editing`, task 2.1). ECMA-376 Part 1: a formula with `@ref` applies to that range,
// and a shared formula follower takes the text of its master (`x:f`, `CT_CellFormula`,
// 18.3.1.40). Formula text is `ST_Formula` (18.18.35), a restriction of `ST_Xstring` (22.9.2.19).
// `x:cfvo/@val` (`CT_Cfvo`, 18.3.1.11) is `ST_Xstring`, a formula for `@type="formula"`
// (`ST_CfvoType`, 18.18.13). Part 3: a formula in `mc:AlternateContent` (7.5) or in an
// `mc:ProcessContent` wrapper (7.3) can be the one that a consumer reads (9.2, 9.3).

import { describe, expect, test } from 'bun:test';
import { buildXlsx, type FixtureWorkbook } from '../../../../../scripts/fixtures/builder.ts';
import { canonicalPackageFingerprint, readXlsx, type XlsxPackage } from '../package/package.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { WorkbookOp } from '../store/ops.ts';
import { fruitWorkbook, fruitXml } from './table-edit-helpers.ts';

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const select = { sheet: 'S', table: 'Fruit' } as const;
const shrinkRows: WorkbookOp = { op: 'resizeTable', ...select, ref: 'A1:B2' };
const growRows: WorkbookOp = { op: 'resizeTable', ...select, ref: 'A1:B5' };
const append: WorkbookOp = { op: 'appendTableRows', ...select, count: 2 };
const renameQty: WorkbookOp = { op: 'renameTableColumn', ...select, column: 5, name: 'Count' };
const renameTable: WorkbookOp = { op: 'renameTable', ...select, name: 'Food' };
const convert: WorkbookOp = { op: 'convertTableToRange', ...select };
const remove: WorkbookOp = { op: 'deleteTable', ...select, confirm: 'delete-values' };

const processed = (body: string) =>
  `<add:wrapper xmlns:add="urn:example:added" xmlns:mc="${MC}" mc:Ignorable="add" ` +
  `mc:ProcessContent="add:wrapper">${body}</add:wrapper>`;
const alternate = (choice: string, fallback: string) =>
  `<mc:AlternateContent xmlns:mc="${MC}" xmlns:foo="urn:example:opt">` +
  `<mc:Choice Requires="foo">${choice}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback>` +
  '</mc:AlternateContent>';

/** Replaces the cell `ref` of `rows`, or adds it as the last cell of its row, or as a new row. */
function put(rows: string, ref: string, xml: string): string {
  const replaced = rows.replace(new RegExp(`<c r="${ref}"[^>]*?(/>|>.*?</c>)`), xml);
  if (replaced !== rows) return replaced;
  const r = ref.replace(/^[A-Z]+/, '');
  const added = rows.replace(new RegExp(`(<row r="${r}"[^>]*>.*?)(</row>)`), `$1${xml}$2`);
  return added !== rows ? added : `${rows}<row r="${r}">${xml}</row>`;
}

/** The `Fruit` workbook with cells of sheet `S` (index 0) or `Plain` (index 1) replaced. */
function book(
  cells: Readonly<Record<string, string>>,
  options: { sheet?: number; qty?: string; edit?: (wb: FixtureWorkbook) => FixtureWorkbook } = {}
): XlsxPackage {
  const qty = options.qty ?? 'Qty';
  const wb = fruitWorkbook({ table: fruitXml().replace('name="Qty"', `name="${qty}"`) });
  const at = options.sheet ?? 0;
  const sheets = wb.sheets.map((s, i) => {
    let rows = i === 0 ? s.rows.replace('>Qty<', `>${qty}<`) : s.rows;
    if (i === at) for (const [ref, xml] of Object.entries(cells)) rows = put(rows, ref, xml);
    return { ...s, rows };
  });
  const next = { ...wb, sheets };
  const read = readXlsx(buildXlsx(options.edit ? options.edit(next) : next));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

const cell = (ref: string, content: string, value = 1) =>
  `<c r="${ref}">${content}<v>${value}</v></c>`;
const f = (text: string) => `<f>${text}</f>`;
const master = (text: string, ref = 'A2:A3') => `<f t="shared" si="0" ref="${ref}">${text}</f>`;
const follower = (text = '') => `<f t="shared" si="0">${text}</f>`;

/** The outcome of one op: `ok`, or the code and subject of the refusal, which writes nothing. */
function outcome(pkg: XlsxPackage, op: WorkbookOp): string {
  const store = new WorkbookDocumentStore(pkg);
  const before = canonicalPackageFingerprint(store.package);
  const result = store.transact([op]);
  if (result.ok) return 'ok';
  expect(canonicalPackageFingerprint(store.package)).toBe(before);
  return `${result.rejection.code} ${result.rejection.subject}`;
}

const expectAll = (cases: readonly (readonly [string, XlsxPackage, WorkbookOp, string])[]) => {
  for (const [label, pkg, op, want] of cases)
    expect([label, outcome(pkg, op)]).toEqual([label, want]);
};

describe('formula groups that a resize moves', () => {
  test('a follower that leaves takes every master text of its group', () => {
    const shared = (a2: string, a3: string) =>
      book({ A2: cell('A2', a2, 3), A3: cell('A3', a3, 5) });
    expectAll([
      // The follower A3 takes the master text, and it is the cell that leaves the table.
      ['empty follower', shared(master('[@Qty]'), follower()), shrinkRows, 'table-reference S!A3'],
      [
        'follower with its own text',
        shared(master('[@Qty]'), follower('B3')),
        shrinkRows,
        'table-reference S!A3',
      ],
      [
        'processed master and follower',
        shared(processed(master('[@Qty]')), processed(follower())),
        shrinkRows,
        'table-reference S!A3',
      ],
      [
        'master in the choice',
        shared(alternate(master('[@Qty]'), master('B2')), follower()),
        shrinkRows,
        'table-reference S!A3',
      ],
      [
        'master in the fallback',
        shared(alternate(master('B2'), master('[@Qty]')), follower()),
        shrinkRows,
        'table-reference S!A3',
      ],
      [
        'follower outside the master range',
        shared(master('[@Qty]', 'A2'), follower('B3')),
        shrinkRows,
        'table-reference S!A3',
      ],
      [
        'follower with no master',
        book({ A3: cell('A3', follower(), 5) }),
        shrinkRows,
        'table-reference S!A3',
      ],
      [
        // An array formula on another sheet whose range holds a row that the resize removes.
        'array formula across the edge',
        book({ D2: cell('D2', '<f t="array" ref="D2:D3">Fruit[@Qty]</f>', 3) }, { sheet: 1 }),
        shrinkRows,
        'table-reference Plain!D2',
      ],
    ]);
  });

  test('the controls: a group that stays, and a group with plain references', () => {
    expectAll([
      [
        'plain shared text',
        book({ A2: cell('A2', master('B2'), 3), A3: cell('A3', follower(), 5) }),
        shrinkRows,
        'ok',
      ],
      ['kept shared range', book({ A2: cell('A2', master('[@Qty]', 'A2'), 3) }), shrinkRows, 'ok'],
      [
        'kept array range',
        book({ D2: cell('D2', '<f t="array" ref="D2">Fruit[@Qty]</f>', 3) }, { sheet: 1 }),
        shrinkRows,
        'ok',
      ],
    ]);
  });
});

describe('every formula of a cell, also in a processed wrapper', () => {
  test('a wrapped reference refuses the edits that change what it names', () => {
    expectAll([
      [
        'processed',
        book({ A3: cell('A3', processed(f('[@Qty]')), 5) }),
        shrinkRows,
        'table-reference S!A3',
      ],
      [
        'processed in a choice',
        book({ A3: cell('A3', alternate(processed(f('[@Qty]')), f('B3')), 5) }),
        shrinkRows,
        'table-reference S!A3',
      ],
      // The only formula of the workbook is processed: the sheet is still read.
      [
        'sole processed formula',
        book({ D1: cell('D1', processed(f('SUM(Fruit[Qty])')), 8) }),
        renameQty,
        'table-reference S!D1',
      ],
    ]);
  });

  test('the controls: wrapped formulas with plain references', () => {
    expectAll([
      ['processed plain', book({ A3: cell('A3', processed(f('B3')), 5) }), shrinkRows, 'ok'],
      [
        'sole processed plain',
        book({ D1: cell('D1', processed(f('SUM(B2:B3)')), 8) }),
        renameQty,
        'ok',
      ],
    ]);
  });
});

describe('row references on any sheet, for a resize and an append', () => {
  test('a this row reference on a row that the edit adds or removes refuses', () => {
    expectAll([
      [
        'other sheet, short',
        book({ D3: cell('D3', f('Fruit[@Qty]')) }, { sheet: 1 }),
        shrinkRows,
        'table-reference Plain!D3',
      ],
      [
        'other sheet, long',
        book({ D3: cell('D3', f('Fruit[[#This Row],[Qty]]')) }, { sheet: 1 }),
        shrinkRows,
        'table-reference Plain!D3',
      ],
      [
        'table sheet, append',
        book({ D4: cell('D4', f('Fruit[@Qty]')) }),
        append,
        'table-reference S!D4',
      ],
      [
        'other sheet, append',
        book({ D4: cell('D4', f('Fruit[@Qty]')) }, { sheet: 1 }),
        append,
        'table-reference Plain!D4',
      ],
      [
        'other sheet, grow',
        book({ D4: cell('D4', f('Fruit[@Qty]')) }, { sheet: 1 }),
        growRows,
        'table-reference Plain!D4',
      ],
    ]);
  });

  test('the controls: kept rows, rows past the edit, whole columns and other sheets', () => {
    expectAll([
      ['kept row', book({ D2: cell('D2', f('Fruit[@Qty]')) }, { sheet: 1 }), shrinkRows, 'ok'],
      [
        'whole column',
        book({ D3: cell('D3', f('SUM(Fruit[Qty])')) }, { sheet: 1 }),
        shrinkRows,
        'ok',
      ],
      [
        'row past the append',
        book({ D6: cell('D6', f('Fruit[@Qty]')) }, { sheet: 1 }),
        append,
        'ok',
      ],
      // A reference without a table name outside every table names no table, before and after.
      ['no table name', book({ D4: cell('D4', f('[@Qty]')) }, { sheet: 1 }), append, 'ok'],
    ]);
  });
});

describe('escaped formula text (ST_Formula, ST_Xstring)', () => {
  const named = (qty: string, text: string) => book({ D1: cell('D1', f(text), 8) }, { qty });
  test('a formula is decoded once before it is compared with a column name', () => {
    expectAll([
      [
        'escaped underscore',
        named('Qty_x005F_x0041_', 'SUM(Fruit[Qty_x005F_x0041_])'),
        renameQty,
        'table-reference S!D1',
      ],
      [
        'escaped carriage return',
        named('Qty_x000D_2024', 'SUM(Fruit[Qty_x000D_2024])'),
        renameQty,
        'table-reference S!D1',
      ],
    ]);
  });

  test('the controls: an escape that names another column, and a constant', () => {
    expectAll([
      // The column is `Qty_x0041_`; the formula names `QtyA`, which no column has.
      ['other column', named('Qty_x005F_x0041_', 'SUM(Fruit[Qty_x0041_])'), renameQty, 'ok'],
      ['constant', named('Qty_x005F_x0041_', 'SUM(1,2)'), renameQty, 'ok'],
    ]);
  });
});

describe('conditional formatting thresholds (x:cfvo/@val)', () => {
  const scale = (val: string, wrap: (x: string) => string = (x) => x) =>
    book(
      {},
      {
        edit: (wb) => ({
          ...wb,
          sheets: [
            {
              ...wb.sheets[0]!,
              afterMerges: wrap(
                '<conditionalFormatting sqref="C2:C3"><cfRule type="colorScale" priority="1">' +
                  `<colorScale><cfvo type="formula" val="${val}"/><cfvo type="max"/>` +
                  '<color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale></cfRule>' +
                  '</conditionalFormatting>'
              ),
            },
            ...wb.sheets.slice(1),
          ],
        }),
      }
    );

  test('a threshold that names the table refuses each edit that changes the name', () => {
    for (const op of [renameQty, renameTable, convert, remove])
      expect([op.op, outcome(scale('MIN(Fruit[Qty])'), op)]).toEqual([
        op.op,
        'table-reference S!C2:C3',
      ]);
    for (const op of [renameTable, convert, remove])
      expect([op.op, outcome(scale('MIN(Fruit)'), op)]).toEqual([op.op, 'table-reference S!C2:C3']);
    expect(outcome(scale('MIN(Fruit[Qty_x005F_x0041_])'), renameQty)).toBe('ok');
  });

  test('the controls: an absolute range, and a bare table name for a column rename', () => {
    for (const op of [renameQty, renameTable, convert, remove])
      expect([op.op, outcome(scale('MIN($B$2:$B$3)'), op)]).toEqual([op.op, 'ok']);
    expect(outcome(scale('MIN(Fruit)'), renameQty)).toBe('ok');
  });
});
