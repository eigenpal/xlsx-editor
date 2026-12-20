/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The source of design D1 (workbook-formulas task 3.2): the test `CellSource` over a package,
// with the stored `x:v` (ECMA-376 Part 1, 18.3.1.96) of each formula cell, and each cell of an
// array formula or data table `@ref` (18.3.1.40, `ST_CellFormulaType` 18.18.6) as `unknown`.
import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { formatCellRef } from '@xlsx-editor.dev/core/store';
import {
  NS_R,
  NS_X,
  REL_BASE,
  buildXlsx,
  c,
  row,
} from '../../../../../scripts/fixtures/builder.ts';
import {
  CALC_FIXTURE_PATH,
  calcFormulaCells,
} from '../../../../../scripts/fixtures/calc-catalog.ts';
import type { CellArea, CellSource, SourceCell } from '../source';
import { inArea } from '../source';
import { packageSource } from './package-source';

const ROOT = join(import.meta.dir, '../../../../..');
const enc = new TextEncoder();
const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml';

const table = (id: number, name: string, ref: string): Uint8Array =>
  enc.encode(
    `<table xmlns="${NS_X}" id="${id}" name="${name}" displayName="${name}" ref="${ref}">` +
      `<tableColumns count="1"><tableColumn id="1" name="Amount"/></tableColumns></table>`
  );

/** A small synthetic workbook with each kind of cell that the source reads. */
function workbook(): Uint8Array {
  return buildXlsx({
    strings: ['shared text'],
    styles: {
      cellXfs: [
        '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
      ],
    },
    definedNames:
      '<definedName name="Rate" localSheetId="0">Data!$A$1</definedName>' +
      '<definedName name="Rate">Data!$A$2</definedName>' +
      '<definedName name="Dup">Data!$A$1</definedName>' +
      '<definedName name="DUP">Data!$A$2</definedName>' +
      '<definedName name="orders">Data!$J$1</definedName>' +
      '<definedName name="Lost" localSheetId="99">1</definedName>',
    sheets: [
      {
        name: 'Data',
        rows:
          row(1, [
            c('A1', 7),
            `<c r="B1"><f>A1+1</f><v>8</v></c>`,
            `<c r="C1"><f t="shared" ref="C1:C3" si="0">A1+1</f><v>8</v></c>`,
            `<c r="E1"><f t="array" ref="E1:E3">A1:A3*2</f><v>14</v></c>`,
          ]) +
          row(2, [
            c('A2', 'text'),
            `<c r="B2"><f>A1*2</f></c>`,
            `<c r="C2"><f t="shared" si="0"/><v>1</v></c>`,
            c('E2', 0),
            `<c r="G2"><f t="dataTable" ref="G2:H3" dt2D="0" dtr="1" r1="A1"/><v>1</v></c>`,
          ]) +
          row(3, [
            c('A3', 0, { t: 's' }),
            `<c r="B3" t="str"><f>"x"</f><v>x</v></c>`,
            `<c r="C3"><f t="shared" si="0"/></c>`,
            c('H3', 2),
          ]) +
          row(4, [c('A4', true), `<c r="B4" t="e"><f>1/0</f><v>#DIV/0!</v></c>`]) +
          row(5, [c('A5', '#N/A', { t: 'e' }), `<c r="B5" t="e"><f>X()</f><v>#SPILL!</v></c>`]) +
          row(6, [c('A6', '#SPILL!', { t: 'e' }), `<c r="B6" t="b"><f>TRUE</f><v>1</v></c>`]) +
          row(7, [c('A7', '2024-01-01', { t: 'd' })]) +
          row(8, [`<c r="A8" s="1"/>`]) +
          row(9, [c('A9', 'bad', { t: 'n' })]),
        rels: [
          ['rIdT1', `${REL_BASE}/table`, '../tables/table1.xml'],
          ['rIdT2', `${REL_BASE}/table`, '../tables/table2.xml'],
        ],
      },
      { name: 'Twin', rows: row(1, [`<c r="A1"><f>1+1</f></c>`]) },
      { name: 'TWIN', rows: '' },
      // An array formula whose `@ref` covers the grid.
      { name: 'Wide', rows: row(1, [`<c r="C1"><f t="array" ref="XFD1048576:a1">1</f></c>`]) },
    ],
    extraParts: [
      ['xl/tables/table1.xml', `${CT}.table+xml`, table(1, 'Sales', 'J1:J2')],
      ['xl/tables/table2.xml', `${CT}.table+xml`, table(2, 'Orders', 'K1:K2')],
      [
        'xl/chartsheets/sheet1.xml',
        `${CT}.chartsheet+xml`,
        enc.encode(
          `<chartsheet xmlns="${NS_X}" xmlns:r="${NS_R}"><sheetViews><sheetView workbookViewId="0"/></sheetViews></chartsheet>`
        ),
        `${REL_BASE}/chartsheet`,
      ],
    ],
    extraSheets: '<sheet name="Chart" sheetId="9" r:id="rIdX3"/>',
  });
}

const source = packageSource(workbook());
const at = (ref: string, sheet = 'Data') => {
  const m = /^([A-Z]+)([0-9]+)$/.exec(ref)!;
  let col = 0;
  for (const ch of m[1]!) col = col * 26 + ch.charCodeAt(0) - 64;
  return source.cell(sheet, Number(m[2]) - 1, col - 1);
};
const area = (top: number, left: number, bottom: number, right: number): CellArea => ({
  top,
  left,
  bottom,
  right,
});
const list = (src: CellSource, sheet: string, a: CellArea, most = Infinity) => {
  const out: [string, string][] = [];
  for (const { row: r, col, input } of src.cells(sheet, a)) {
    if (out.length >= most) break;
    out.push([formatCellRef({ row: r, col }), input.kind]);
  }
  return out;
};

describe('value cells', () => {
  test('each value kind, an empty cell, and what the source cannot read', () => {
    expect(at('A1')).toEqual({ kind: 'number', value: 7 });
    expect(at('A2')).toEqual({ kind: 'string', text: 'text' });
    expect(at('A3')).toEqual({ kind: 'string', text: 'shared text' });
    expect(at('A4')).toEqual({ kind: 'boolean', value: true });
    expect(at('A5')).toEqual({ kind: 'error', code: '#N/A' });
    // An error value outside 18.17.3, a date, and a number that core cannot read.
    expect(at('A6')).toEqual({ kind: 'unknown' });
    expect(at('A7')).toEqual({ kind: 'unknown' });
    expect(at('A9')).toEqual({ kind: 'unknown' });
    // A styled cell with no value, and a cell with no `x:c`.
    expect(at('A8')).toEqual({ kind: 'empty' });
    expect(at('Z99')).toEqual({ kind: 'empty' });
  });
});

describe('formula cells', () => {
  test('the stored x:v of each formula cell, or null', () => {
    expect(at('B1')).toEqual({
      kind: 'formula',
      text: 'A1+1',
      type: 'normal',
      stored: { kind: 'number', value: 8 },
    });
    expect(at('B2')).toEqual({ kind: 'formula', text: 'A1*2', type: 'normal', stored: null });
    expect(at('B3')).toMatchObject({ stored: { kind: 'string', text: 'x' } });
    expect(at('B4')).toMatchObject({ stored: { kind: 'error', code: '#DIV/0!' } });
    expect(at('B6')).toMatchObject({ stored: { kind: 'boolean', value: true } });
    // A stored error outside 18.17.3 is no value that the engine can read.
    expect(at('B5')).toMatchObject({ kind: 'formula', text: 'X()', stored: null });
  });

  test('a shared formula child gives the moved text of its master', () => {
    expect(at('C1')).toMatchObject({
      text: 'A1+1',
      type: 'shared',
      stored: { kind: 'number', value: 8 },
    });
    expect(at('C2')).toMatchObject({
      text: 'A2+1',
      type: 'shared',
      stored: { kind: 'number', value: 1 },
    });
    expect(at('C3')).toMatchObject({ text: 'A3+1', type: 'shared', stored: null });
  });

  test('each cell of an array formula or data table @ref is unknown, other than its x:f cell', () => {
    expect(at('E1')).toEqual({
      kind: 'formula',
      text: 'A1:A3*2',
      type: 'array',
      stored: { kind: 'number', value: 14 },
    });
    // E2 has an x:c with a value; E3 has no x:c.
    expect(at('E2')).toEqual({ kind: 'unknown' });
    expect(at('E3')).toEqual({ kind: 'unknown' });
    expect(at('E4')).toEqual({ kind: 'empty' });
    expect(at('G2')).toMatchObject({
      kind: 'formula',
      type: 'dataTable',
      stored: { kind: 'number', value: 1 },
    });
    for (const ref of ['H2', 'G3', 'H3']) expect(at(ref)).toEqual({ kind: 'unknown' });
    // An @ref over the grid, written from its far end and in lower case, covers every cell.
    expect(at('A1', 'Wide')).toEqual({ kind: 'unknown' });
    expect(at('XFD1048576', 'Wide')).toEqual({ kind: 'unknown' });
    expect(at('C1', 'Wide')).toMatchObject({ kind: 'formula', type: 'array' });
  });
});

describe('cells of an area', () => {
  test('the existing cells in sheet order, never the grid', () => {
    expect(list(source, 'Data', area(0, 0, 1048575, 0))).toEqual([
      ['A1', 'number'],
      ['A2', 'string'],
      ['A3', 'string'],
      ['A4', 'boolean'],
      ['A5', 'error'],
      ['A6', 'unknown'],
      ['A7', 'unknown'],
      ['A8', 'empty'],
      ['A9', 'unknown'],
    ]);
    expect(list(source, 'Data', area(0, 1, 1, 2))).toEqual([
      ['B1', 'formula'],
      ['C1', 'formula'],
      ['B2', 'formula'],
      ['C2', 'formula'],
    ]);
    expect(list(source, 'Data', area(20, 0, 1048575, 16383))).toEqual([]);
  });

  test('the positions of an array formula or data table range with no x:c are unknown', () => {
    expect(list(source, 'Data', area(0, 4, 4, 4))).toEqual([
      ['E1', 'formula'],
      ['E2', 'unknown'],
      ['E3', 'unknown'],
    ]);
    expect(list(source, 'Data', area(1, 6, 2, 7))).toEqual([
      ['G2', 'formula'],
      ['H2', 'unknown'],
      ['G3', 'unknown'],
      ['H3', 'unknown'],
    ]);
  });

  test('the positions come lazily, so a reader that stops reads no further', () => {
    // The range of `Wide` covers the grid: the first positions come at once.
    expect(list(source, 'Wide', area(0, 0, 1048575, 16383), 4)).toEqual([
      ['A1', 'unknown'],
      ['B1', 'unknown'],
      ['C1', 'formula'],
      ['D1', 'unknown'],
    ]);
    const positions = source.cells('Wide', area(5, 3, 1048575, 16383))[Symbol.iterator]();
    expect(positions.next().value).toMatchObject({ row: 5, col: 3, input: { kind: 'unknown' } });
  });

  test('every position is inside its area', () => {
    const a = area(0, 1, 2, 6);
    for (const { row: r, col } of source.cells('Data', a)) expect(inArea(a, r, col)).toBe(true);
  });
});

describe('sheets and names', () => {
  test('a sheet by key, and the sheets that the source cannot give', () => {
    expect(source.sheet('DATA')).toEqual({ id: 'Data' });
    expect(source.sheet('TWIN')).toEqual({ unavailable: true });
    expect(source.sheet('CHART')).toEqual({ unavailable: true });
    expect(source.sheet('NOSHEET')).toBeUndefined();
    expect(source.sheet('__PROTO__')).toBeUndefined();
    expect(source.sheet('Data')).toBeUndefined();
  });

  test('names by scope and key, tables, and two names of one key', () => {
    expect(source.name('RATE', 'Data')).toEqual({ kind: 'defined', text: 'Data!$A$1' });
    expect(source.name('RATE', null)).toEqual({ kind: 'defined', text: 'Data!$A$2' });
    // The source gives one scope; the engine looks in the workbook scope after it (D4).
    expect(source.name('RATE', 'Twin')).toBeUndefined();
    expect(source.name('DUP', null)).toEqual({ kind: 'ambiguous' });
    expect(source.name('SALES', null)).toEqual({ kind: 'table' });
    expect(source.name('ORDERS', null)).toEqual({ kind: 'ambiguous' });
    expect(source.name('LOST', null)).toBeUndefined();
    for (const key of ['__PROTO__', 'CONSTRUCTOR', 'PROTOTYPE', 'Rate'])
      expect(source.name(key, null)).toBeUndefined();
  });
});

describe('formula cells of the workbook', () => {
  test('every formula cell in sheet order, in a new iterable for each call', () => {
    const refs = [...source.formulas()].map((f) => `${f.sheet}!${formatCellRef(f)}:${f.available}`);
    expect(refs).toEqual([
      'Data!B1:true',
      'Data!C1:true',
      'Data!E1:true',
      'Data!B2:true',
      'Data!C2:true',
      'Data!G2:true',
      'Data!B3:true',
      'Data!C3:true',
      'Data!B4:true',
      'Data!B5:true',
      'Data!B6:true',
      'Twin!A1:true',
      'Wide!C1:true',
    ]);
    expect([...source.formulas()].length).toBe(refs.length);
  });

  test('a source over the calculation fixture: each formula cell, its text, and no stored value', () => {
    const fixture = packageSource(readFileSync(join(ROOT, CALC_FIXTURE_PATH)));
    const cells = [...fixture.formulas()];
    const catalog = calcFormulaCells();
    expect(cells.map((f) => `${f.sheet}!${formatCellRef(f)}`)).toEqual(
      catalog.map((f) => `${f.sheet}!${f.ref}`)
    );
    for (const [i, f] of cells.entries()) {
      const cell = fixture.cell(f.sheet, f.row, f.col);
      expect(cell.kind).toBe('formula');
      if (cell.kind !== 'formula') continue;
      expect(f.available).toBe(true);
      expect(cell.stored).toBeNull();
      if (cell.type === 'normal') expect(cell.text).toBe(catalog[i]!.formula);
    }
  });
});

/** A source over one small workbook. */
const tiny = (options: Parameters<typeof buildXlsx>[0]): CellSource =>
  packageSource(buildXlsx(options));
const kindAt = (src: CellSource, sheet: string, row: number, col: number) =>
  src.cell(sheet, row, col).kind;
const textOf = (cell: SourceCell) => (cell.kind === 'formula' ? cell.text : cell.kind);

describe('shared formulas (18.3.1.40)', () => {
  const shared = (childF: string) =>
    tiny({
      sheets: [
        {
          name: 'Data',
          rows:
            row(1, [
              c('A1', 2),
              '<c r="B1"><f t="shared" si="1" ref="B1:B2">A1+1</f><v>3</v></c>',
            ]) + row(2, [c('A2', 4), `<c r="B2">${childF}<v>5</v></c>`]),
        },
      ],
    });

  test('a child ignores its own text: the master overrides, with @si as an unsignedInt', () => {
    for (const childF of [
      '<f t="shared" si="1"/>',
      '<f t="shared" si="1">99</f>',
      '<f t="shared" si="01"/>',
      '<f t="shared" si="0000000001"/>',
      '<f t="shared" si="+1"/>',
      '<f t="shared" si=" 1 "/>',
      '<f t="shared" si="&#x9;+001&#xD;&#xA;">99</f>',
    ])
      expect([childF, textOf(shared(childF).cell('Data', 1, 1))]).toEqual([childF, 'A2+1']);
  });

  test('the formula inside a master range needs both t shared and si to share', () => {
    for (const childF of ['<f t="shared">_x0041_2+9</f>', '<f si="1">A2+9</f>'])
      expect(textOf(shared(childF).cell('Data', 1, 1))).toBe('A2+9');
  });

  test('a group that the source cannot read makes its sheet unavailable', () => {
    for (const childF of [
      '<f t="shared" si="-1"/>',
      '<f t="shared" si="+"/>',
      '<f t="shared" si="1 0"/>',
      '<f t="shared" si="1.0"/>',
      '<f t="shared" si="1e0"/>',
      '<f t="shared" si="4294967296"/>',
      '<f t="shared" si="&#xA0;1"/>',
      '<f t="shared" si="">A2+9</f>',
      '<f t="shared" si="2"/>',
      '<f t="shared"/>',
    ]) {
      const src = shared(childF);
      expect([childF, kindAt(src, 'Data', 1, 1), src.sheet('DATA')]).toEqual([
        childF,
        'unknown',
        { unavailable: true },
      ]);
      expect([...src.formulas()].every((f) => !f.available)).toBe(true);
    }
    // A child outside the @ref of its master, and two masters of one group.
    const outside = tiny({
      sheets: [
        {
          name: 'Data',
          rows:
            row(1, ['<c r="B1"><f t="shared" si="0" ref="B1:B2">A1</f></c>']) +
            row(3, ['<c r="B3"><f t="shared" si="0"/></c>']),
        },
      ],
    });
    expect(outside.sheet('DATA')).toEqual({ unavailable: true });
    const misplaced = tiny({
      sheets: [
        { name: 'Data', rows: row(1, ['<c r="B1"><f t="shared" si="7" ref="B2">A1</f></c>']) },
      ],
    });
    expect(misplaced.sheet('DATA')).toEqual({ unavailable: true });
    const twice = tiny({
      sheets: [
        {
          name: 'Data',
          rows: row(1, [
            '<c r="B1"><f t="shared" si="0" ref="B1">A1</f></c>',
            '<c r="C1"><f t="shared" si=" -00 " ref="C1">A1</f></c>',
          ]),
        },
      ],
    });
    expect(twice.sheet('DATA')).toEqual({ unavailable: true });
  });
});

describe('array formula and data table ranges (ST_Ref, 18.18.62)', () => {
  const block = (body: string) =>
    tiny({
      sheets: [
        {
          name: 'Data',
          rows: row(1, [`<c r="A1">${body}<v>4</v></c>`, c('C1', 2)]) + row(2, [c('C2', 4)]),
        },
      ],
    });

  test('each spelling of a cell reference names the same range', () => {
    for (const ref of ['A1:A2', 'a1:a2', '$A$1:$A$2', 'A01:A02', 'A1:A002', 'A1:$A2', 'A2:A1']) {
      const src = block(`<f t="array" ref="${ref}">C1:C2*2</f>`);
      expect([
        ref,
        kindAt(src, 'Data', 0, 2),
        kindAt(src, 'Data', 1, 0),
        kindAt(src, 'Data', 3, 2),
      ]).toEqual([ref, 'number', 'unknown', 'empty']);
    }
  });

  test('a range that names no cells makes its sheet unavailable', () => {
    for (const body of [
      '<f t="array" ref="">1</f>',
      '<f t="dataTable" ref="">1</f>',
      '<f t="array" ref="B1:A">1</f>',
      '<f t="dataTable" ref="B1:A">1</f>',
      '<f t="array">1</f>',
      '<f t="array" ref="A1:A2:A3">1</f>',
      '<f t="array" ref="XFE1">1</f>',
      '<f t="array" ref="A+1">1</f>',
      '<f t="array" ref="A 1">1</f>',
    ]) {
      const src = block(body);
      expect([body, kindAt(src, 'Data', 0, 2), src.sheet('DATA')]).toEqual([
        body,
        'unknown',
        { unavailable: true },
      ]);
    }
  });

  test('overlapping ranges, in every small area', () => {
    const src = tiny({
      sheets: [
        {
          name: 'Data',
          rows:
            row(1, ['<c r="B1"><f t="array" ref="B1:C3">1</f><v>1</v></c>', c('D1', 8)]) +
            row(2, ['<c r="A2"><f t="dataTable" ref="A2:C2" r1="D1"/><v>2</v></c>', c('B2', 2)]) +
            row(5, [c('E5', 1)]),
        },
      ],
    });
    const model = [
      'B1:formula',
      'C1:unknown',
      'D1:number',
      'A2:formula',
      'B2:unknown',
      'C2:unknown',
      'B3:unknown',
      'C3:unknown',
      'E5:number',
    ];
    let areas = 0;
    for (let top = 0; top <= 4; top += 1)
      for (let bottom = top; bottom <= 4; bottom += 1)
        for (let left = 0; left <= 4; left += 1)
          for (let right = left; right <= 4; right += 1) {
            const expected = model.filter((x) => {
              const r = Number(x.charAt(1)) - 1;
              const col = x.charCodeAt(0) - 65;
              return r >= top && r <= bottom && col >= left && col <= right;
            });
            const actual = list(src, 'Data', area(top, left, bottom, right)).map(
              ([ref, kind]) => `${ref}:${kind}`
            );
            expect(actual).toEqual(expected);
            areas += 1;
          }
    expect(areas).toBe(225);
  });
});

describe('wrapped formulas (mc:AlternateContent)', () => {
  test('the formula and the cached value of a branch, as core reads them', () => {
    const src = packageSource(readFileSync(join(ROOT, 'fixtures/wrapped-formula.xlsx')));
    expect(src.cell('Wrapped', 0, 1)).toEqual({
      kind: 'formula',
      text: '2+2',
      type: 'normal',
      stored: { kind: 'number', value: 4 },
    });
    expect(src.cell('Wrapped', 1, 1)).toEqual({
      kind: 'formula',
      text: '3+3',
      type: 'normal',
      stored: { kind: 'number', value: 6 },
    });
  });

  test('an array range in a branch makes its cells unknown', () => {
    const src = tiny({
      sheets: [
        {
          name: 'Data',
          rows:
            row(1, [
              '<c r="A1"><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x99="urn:example:x99"><mc:Choice Requires="x99"><f>2</f><v>2</v></mc:Choice><mc:Fallback><f t="array" ref="A1:A3">B1:B3*2</f><v>4</v></mc:Fallback></mc:AlternateContent></c>',
              c('B1', 2),
            ]) + row(2, [c('A2', 11)]),
        },
      ],
    });
    expect([
      kindAt(src, 'Data', 1, 0),
      kindAt(src, 'Data', 2, 0),
      kindAt(src, 'Data', 3, 0),
    ]).toEqual(['unknown', 'unknown', 'empty']);
  });
});

describe('sheets that the source cannot read with one meaning', () => {
  const one = (rows: string) => tiny({ sheets: [{ name: 'Data', rows }] });

  test('a duplicate cell, rows out of order, an unknown formula type, and x:f in an inline string', () => {
    for (const rows of [
      `<row r="1"><c r="A1"><v>11</v></c><c r="A1"><v>22</v></c></row>`,
      `<row r="2"><c r="A2"><v>2</v></c></row><row r="1"><c r="A1"><v>1</v></c></row>`,
      `<row r="1"><c r="A1"><f t="other">11</f><v>22</v></c></row>`,
      `<row r="1"><c r="A1" t="inlineStr"><f>42</f><is><t>cached</t></is></c></row>`,
    ]) {
      const src = one(rows);
      expect([rows, kindAt(src, 'Data', 0, 0), src.sheet('DATA')]).toEqual([
        rows,
        'unknown',
        { unavailable: true },
      ]);
      expect([...src.cells('Data', area(0, 0, 9, 9))].map((p) => p.input.kind)).toEqual([
        'unknown',
      ]);
    }
  });

  test('an x:is is no cached value of a formula', () => {
    const src = one(`<row r="1"><c r="A1"><f>42</f><is><t>cached</t></is></c></row>`);
    expect(src.cell('Data', 0, 0)).toMatchObject({ kind: 'formula', text: '42', stored: null });
  });

  test('two sheets of one exact name get two ids, and neither by key', () => {
    const src = tiny({
      sheets: [
        { name: 'Same', rows: row(1, ['<c r="A1"><f>11</f><v>11</v></c>']) },
        { name: 'Same', rows: row(1, ['<c r="A1"><f>22</f><v>22</v></c>']) },
      ],
    });
    expect(
      [...src.formulas()].map((f) => [f.sheet, textOf(src.cell(f.sheet, f.row, f.col))])
    ).toEqual([
      ['[0]Same', '11'],
      ['[1]Same', '22'],
    ]);
    expect(src.sheet('SAME')).toEqual({ unavailable: true });
  });
});

describe('names and tables', () => {
  test('@localSheetId is an unsignedInt, leading zeros included; another value names no scope', () => {
    for (const [local, scoped] of [
      ['1', true],
      ['01', true],
      ['0000000000000001', true],
      ['+1', false],
      [' 1 ', false],
      ['bad', false],
      ['2', false],
    ] as const) {
      const src = tiny({
        definedNames: `<definedName name="Cost" localSheetId="${local}">8</definedName>`,
        sheets: [
          { name: 'First', rows: '' },
          { name: 'Second', rows: '' },
        ],
      });
      expect([local, src.name('COST', 'Second')?.kind, src.name('COST', null)?.kind]).toEqual([
        local,
        scoped ? 'defined' : undefined,
        undefined,
      ]);
    }
  });

  test('a table name needs the table relationship, content type, and x:table root (12.3.21)', () => {
    const tablePart = (ns = NS_X, local = 'table') =>
      enc.encode(
        `<${local} xmlns="${ns}" id="1" name="Rate" displayName="Rate" ref="J1:J2"><tableColumns count="1"><tableColumn id="1" name="Amount"/></tableColumns></${local}>`
      );
    for (const [label, type, contentType, bytes, kind] of [
      ['table', `${REL_BASE}/table`, `${CT}.table+xml`, tablePart(), 'ambiguous'],
      [
        'upper case',
        `${REL_BASE}/table`,
        `${CT}.table+xml`.toUpperCase(),
        tablePart(),
        'ambiguous',
      ],
      ['other relationship case', `${REL_BASE}/Table`, `${CT}.table+xml`, tablePart(), 'defined'],
      ['foreign relationship', 'urn:example/table', `${CT}.table+xml`, tablePart(), 'defined'],
      ['foreign content type', `${REL_BASE}/table`, 'application/xml', tablePart(), 'defined'],
      [
        'foreign namespace',
        `${REL_BASE}/table`,
        `${CT}.table+xml`,
        tablePart('urn:example'),
        'defined',
      ],
      ['other root', `${REL_BASE}/table`, `${CT}.table+xml`, tablePart(NS_X, 'other'), 'defined'],
    ] as const) {
      const src = tiny({
        definedNames: '<definedName name="Rate">Data!$A$1</definedName>',
        sheets: [
          {
            name: 'Data',
            rows: row(1, [c('A1', 42)]),
            rels: [['rIdT', type, '../tables/table1.xml']],
          },
        ],
        extraParts: [['xl/tables/table1.xml', contentType, bytes]],
      });
      expect([label, src.name('RATE', null)?.kind]).toEqual([label, kind]);
    }
  });
});

describe('escaped strings (ST_Xstring, 22.9.2.19)', () => {
  test('formula text, names, sheet names, and table names decode their escapes once', () => {
    const src = tiny({
      definedNames:
        '<definedName name="R_x0061_te">Ab_x0063_!_x0024_A_x0024_1</definedName>' +
        '<definedName name="Lit_x005F_x0031_">1</definedName>',
      sheets: [
        {
          name: 'Ab_x0063_',
          rows:
            row(1, [
              c('A1', 7),
              `<c r="B1" t="str"><f>"_x0008_"</f><v>_x0008_</v></c>`,
              `<c r="C1" t="str"><f>"_x005F_x0008_"</f><v>_x005F_x0008_</v></c>`,
              `<c r="D1" t="str"><f t="shared" si="0" ref="D1:D2">A1&amp;"_x0041_"</f><v>7A</v></c>`,
            ]) + row(2, [c('A2', 8), `<c r="D2" t="str"><f t="shared" si="0"/><v>8A</v></c>`]),
          rels: [['rIdT', `${REL_BASE}/table`, '../tables/table1.xml']],
        },
      ],
      extraParts: [['xl/tables/table1.xml', `${CT}.table+xml`, table(1, 'T_x0061_x', 'J1:J2')]],
    });
    expect(src.sheet('ABC')).toEqual({ id: 'Abc' });
    expect(src.cell('Abc', 0, 1)).toEqual({
      kind: 'formula',
      text: '"\b"',
      type: 'normal',
      stored: { kind: 'string', text: '\b' },
    });
    expect(src.cell('Abc', 0, 2)).toMatchObject({
      text: '"_x0008_"',
      stored: { kind: 'string', text: '_x0008_' },
    });
    expect(src.cell('Abc', 0, 3)).toMatchObject({ text: 'A1&"A"' });
    expect(src.cell('Abc', 1, 3)).toMatchObject({ text: 'A2&"A"', type: 'shared' });
    expect(src.name('RATE', null)).toEqual({ kind: 'defined', text: 'Abc!$A$1' });
    expect(src.name('LIT_X0031_', null)).toEqual({ kind: 'defined', text: '1' });
    expect(src.name('TAX', null)).toEqual({ kind: 'table' });
    expect(src.name('R_X0061_TE', null)).toBeUndefined();
  });
});

describe('whole columns and whole rows in an @ref (ST_Ref, 18.18.62)', () => {
  const block = (ref: string) =>
    tiny({
      sheets: [
        {
          name: 'Data',
          rows:
            row(1, [`<c r="A1"><f t="array" ref="${ref}">1</f><v>1</v></c>`]) +
            row(2, [c('B2', 5)]),
        },
      ],
    });
  const kinds = (src: CellSource) =>
    [
      [0, 0],
      [0, 1],
      [1, 0],
      [1, 1],
      [2, 2],
    ].map(([r, col]) => kindAt(src, 'Data', r!, col!));

  test('columns and rows read as the whole grid edge they name', () => {
    for (const ref of ['A:A', '$a:$A', 'A1:A1048576'])
      expect([ref, kinds(block(ref))]).toEqual([
        ref,
        ['formula', 'empty', 'unknown', 'number', 'empty'],
      ]);
    for (const ref of ['1:1', '$01:$01', 'A1:XFD1'])
      expect([ref, kinds(block(ref))]).toEqual([
        ref,
        ['formula', 'unknown', 'empty', 'number', 'empty'],
      ]);
  });

  test('a mix of a column and a row, or one end alone, names no range', () => {
    for (const ref of ['A:1', 'A1:B', 'A', '1', 'A:XFE', '0:1', '1:1048577']) {
      const src = block(ref);
      expect([ref, src.sheet('DATA')]).toEqual([ref, { unavailable: true }]);
    }
  });

  test('an absolute row marker must be followed by row digits', () => {
    for (const ref of ['A$:A', 'A:A$', '$A$:$A$', 'B$:A$']) {
      expect([ref, block(ref).sheet('DATA')]).toEqual([ref, { unavailable: true }]);
    }
    expect(block('$A$1:$A$2').sheet('DATA')).toEqual({ id: 'Data' });
  });
});

describe('unique sheet ids', () => {
  test('an id by position never meets the name of another sheet', () => {
    const src = tiny({
      sheets: [
        { name: 'Same', rows: row(1, ['<c r="A1"><f>11</f><v>11</v></c>']) },
        { name: 'Same', rows: row(1, ['<c r="A1"><f>12</f><v>12</v></c>']) },
        { name: '[0]Same', rows: row(1, ['<c r="A1"><f>13</f><v>13</v></c>']) },
      ],
    });
    const read = [...src.formulas()].map((f) => [f.sheet, textOf(src.cell(f.sheet, f.row, f.col))]);
    expect(read).toEqual([
      ['[0.1]Same', '11'],
      ['[1]Same', '12'],
      ['[0]Same', '13'],
    ]);
    expect(new Set(read.map(([id]) => id)).size).toBe(3);
  });
});
