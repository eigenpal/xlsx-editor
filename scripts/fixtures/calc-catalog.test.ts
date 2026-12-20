// The calculation fixture of design D7 (workbook-formulas task 1.1): deterministic, current,
// without a cached value, with no external content, and with each case of the task on the sheet
// and with the inputs that the task names.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import {
  attr,
  child,
  contentTypeOf,
  readXlsx,
  relationshipsOf,
  sheetIndex,
  textOf,
  workbookIndex,
  xmlPartOf,
  type XlsxPackage,
} from '../../packages/core/src/store/index.ts';
import { buildXlsx, c, row } from './builder.ts';
import {
  CALC_FIXTURE_PATH,
  CALC_SHEETS,
  calcFormulaCells,
  calcWorkbook,
  type CalcCell,
} from './calc-catalog.ts';

const ROOT = join(import.meta.dir, '..', '..');
const committed = new Uint8Array(readFileSync(join(ROOT, CALC_FIXTURE_PATH)));

function open(bytes: Uint8Array): XlsxPackage {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

/** Each `x:c` of each worksheet: its sheet, reference, formula text, type, and stored value. */
function cellsOf(pkg: XlsxPackage) {
  const out: {
    sheet: string;
    ref: string;
    f: string | undefined;
    fType: string | undefined;
    hasV: boolean;
  }[] = [];
  for (const sheet of workbookIndex(pkg)!.sheets) {
    const index = sheetIndex(xmlPartOf(pkg, sheet.partName!)!);
    for (const key of index.order) {
      const el = index.cells.get(key)!.el;
      const f = child(el, 'x:f');
      out.push({
        sheet: sheet.name,
        ref: attr(el, 'r')!,
        f: f ? textOf(f) : undefined,
        fType: f ? attr(f, 't') : undefined,
        hasV: child(el, 'x:v') !== undefined,
      });
    }
  }
  return out;
}

/** The formula cells of a package that hold a cached value: the fault the fixture must not have. */
const cachedFormulas = (pkg: XlsxPackage) =>
  cellsOf(pkg)
    .filter((cell) => cell.f !== undefined && cell.hasV)
    .map((cell) => `${cell.sheet}!${cell.ref}`);

describe('the calculation fixture', () => {
  const pkg = open(committed);

  test('the build is deterministic and the committed file is current', () => {
    const first = buildXlsx(calcWorkbook());
    expect(Buffer.compare(Buffer.from(first), Buffer.from(buildXlsx(calcWorkbook())))).toBe(0);
    expect(Buffer.compare(Buffer.from(first), Buffer.from(committed))).toBe(0);
  });

  test('it asks for a full calculation on load and caches no formula result', () => {
    expect(workbookIndex(pkg)!.fullCalcOnLoad).toBe(true);
    expect(cachedFormulas(pkg)).toEqual([]);
  });

  test('the cached-value check finds a cached formula result (negative control)', () => {
    const faulty = open(
      buildXlsx({
        calcPr: 'fullCalcOnLoad="1"',
        sheets: [
          { name: 'S', rows: row(1, [c('A1', 5, { f: '2+3' }), c('A2', undefined, { f: '1' })]) },
        ],
      })
    );
    expect(cachedFormulas(faulty)).toEqual(['S!A1']);
  });

  test('its formula cells are the catalog formula cells, in sheet order', () => {
    const read = cellsOf(pkg)
      .filter((cell) => cell.f !== undefined)
      .map((cell) => `${cell.sheet}!${cell.ref}`);
    expect(read).toEqual(calcFormulaCells().map((cell) => `${cell.sheet}!${cell.ref}`));
    // The shared children and the array formula are written with their own `x:f` form.
    const shared = cellsOf(pkg).filter((cell) => cell.fType === 'shared');
    expect(shared.map((cell) => [cell.ref, cell.f])).toEqual([
      ['B1', 'A1*2'],
      ['B2', ''],
      ['B3', ''],
    ]);
    expect(
      cellsOf(pkg)
        .filter((cell) => cell.fType === 'array')
        .map((cell) => cell.ref)
    ).toEqual(['A1']);
  });

  test('it has no external part, link, connection, query, or macro', () => {
    for (const name of pkg.parts.keys()) {
      for (const rel of relationshipsOf(pkg, name)) expect(rel.external).toBeFalsy();
      expect(name).not.toMatch(/externalLink|connections|queryTable|vbaProject|customXml/i);
    }
    expect(contentTypeOf(pkg, '/xl/workbook.xml')).toBe(
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'
    );
  });

  test('sheet names fold to distinct keys within the sheet name limit', () => {
    const keys = CALC_SHEETS.map((s) => s.name.toUpperCase());
    expect(new Set(keys).size).toBe(keys.length);
    for (const sheet of CALC_SHEETS) expect(sheet.name.length).toBeLessThanOrEqual(31);
  });

  test('each sheet that decides between readings holds exactly one case', () => {
    const decides = CALC_SHEETS.filter((s) => s.decides);
    expect(decides.length).toBeGreaterThanOrEqual(35);
    for (const sheet of decides) {
      const cases = sheet.cells.filter((cell) => 'formula' in cell && !cell.input);
      expect({ sheet: sheet.name, cases: cases.length }).toEqual({ sheet: sheet.name, cases: 1 });
    }
  });
});

/** The value of a cell for the table below: `=text` for a formula, `#E` for an error, `styled`. */
function describeCell(cell: CalcCell): string | number | boolean {
  if ('formula' in cell) return `=${cell.formula}`;
  if ('error' in cell) return cell.error;
  if ('styled' in cell) return 'styled';
  return cell.value;
}

/** A sheet as `{ ref: value }`, or undefined when no sheet holds exactly these cells. */
const sheetCells = (name: string) => {
  const sheet = CALC_SHEETS.find((s) => s.name === name);
  return sheet && Object.fromEntries(sheet.cells.map((cell) => [cell.ref, describeCell(cell)]));
};

describe('the cases of task 1.1', () => {
  // Each case that decides between readings, with the exact inputs and cell of the task.
  const own: [string, Record<string, string | number | boolean>][] = [
    ['PowZeroZero', { A1: '=0^0' }],
    ['PowZeroNegative', { A1: '=0^-1' }],
    ['TruePlusOne', { A1: '=TRUE+1' }],
    ['NumberLessText', { A1: '=1<"a"' }],
    ['TextEqualCase', { A1: '="a"="A"' }],
    ['TextLessCase', { A1: '="a"<"B"' }],
    ['TextLessSpace', { A1: '="a b"<"ab"' }],
    ['DigitLessLetter', { A1: '="1"<"a"' }],
    ['SumIferrorRange', { A1: 2, A2: '#DIV/0!', A3: 3, C2: '=SUM(IFERROR(A1:A3,0))' }],
    ['RangeOperatorInside', { A1: 1, A2: 2, A3: 3, C2: '=A1:A3+1' }],
    ['RangeOperatorOutside', { A1: 1, A2: 2, A3: 3, C5: '=A1:A3+1' }],
    ['RangeResultInside', { A1: 1, A2: 2, A3: 3, C2: '=A1:A3' }],
    ['RangeResultOutside', { A1: 1, A2: 2, A3: 3, C5: '=A1:A3' }],
    ['SumIfRange', { A1: 1, A2: 2, A3: 4, C2: '=SUM(IF(TRUE,A1:A3))' }],
    ['UnionOverlap', { A1: 5, C1: '=SUM((A1,A1))' }],
    [
      'VlookupCase',
      { A1: 'a', A2: 'b', A3: 'c', B1: 1, B2: 2, B3: 3, C1: '=VLOOKUP("B",A1:B3,2,TRUE)' },
    ],
    ['VlookupEmptyKey', { A1: 'styled', A2: 0, B1: 1, B2: 2, C1: '=VLOOKUP(0,A1:B3,2,FALSE)' }],
    ['MatchEmptyFour', { B1: 1, B2: 0, B3: '=""', B4: false, C1: '=MATCH(A1,B1:B4,0)' }],
    ['MatchEmptyThree', { B1: 1, B2: '=""', B3: 0, C1: '=MATCH(A1,B1:B3,0)' }],
    [
      'VlookupEmptyApprox',
      { D1: 0, D2: 1, D3: 2, E1: 10, E2: 20, E3: 30, C1: '=VLOOKUP(A1,D1:E3,2,TRUE)' },
    ],
    ['IferrorEmptyValue', { C1: '=IFERROR(A1,0)' }],
    ['IferrorEmptyFallback', { C1: '=IFERROR(1/0,A1)' }],
    ['MidPastEnd', { A1: '=MID("abcdef",4,5)' }],
    ['MidStartPastEnd', { A1: '=MID("abc",5,1)' }],
    ['CountaText', { A1: 1, A2: 'x', A3: 3, C1: '=COUNTA(A1:A3)' }],
    ['OrText', { A1: 'a', A2: 'b', C1: '=OR(A1:A2)' }],
    ['SumAbsArray', { A1: '=SUM(ABS({-1,-2,3}))' }],
    ['LeftFraction', { A1: '=LEFT("abc",1.5)' }],
    ['MidFraction', { A1: '=MID("abcdef",2.5,2)' }],
    ['IndexFraction', { A1: 1, A2: 2, A3: 3, C1: '=INDEX(A1:A3,1.5)' }],
    ['RoundFraction', { A1: '=ROUND(1.25,1.9)' }],
    ['RoundNegativeFraction', { A1: '=ROUND(15,-0.6)' }],
    ['LeftNegativeFraction', { A1: '=LEFT("abc",-0.5)' }],
    // The examples of 18.17.7.53, 18.17.7.205, and 18.17.7.212, with B3 = 0 as they state.
    ['CountaArray', { A1: '=COUNTA({1,2,3,4,5})' }],
    ['CountaArrayArgs', { A1: '=COUNTA({1,2,3,4,5},6,"7")' }],
    ['CountaArrayText', { A1: '=COUNTA({1,"x",3})' }],
    ['MaxZeroCell', { B3: 0, A1: '=MAX(-10,-12,-15,B3)' }],
    ['MinZeroCell', { B3: 0, A1: '=MIN(10,12,15,B3)' }],
    // Task 6.4: each lookup case with A1:A3, B1:B3, and C1:E1.
    ...(
      [
        ['IndexOneRow', 'G1', 'INDEX(C1:E1,2)'],
        ['IndexRowOnly2', 'G2', 'INDEX(A1:B3,2)'],
        ['IndexRowOnly9', 'G9', 'INDEX(A1:B3,2)'],
        ['IndexRowOnlyB9', 'B9', 'INDEX(A1:B3,2)'],
        ['IndexZero2', 'G2', 'INDEX(A1:A3,0)'],
        ['IndexZero9', 'G9', 'INDEX(A1:A3,0)'],
        ['IndexZeroCol2', 'G2', 'INDEX(A1:A3,0,1)'],
        ['IndexZeroCol9', 'G9', 'INDEX(A1:A3,0,1)'],
        ['IndexNegative', 'G2', 'INDEX(A1:A3,-1)'],
        ['IndexNegativeFraction', 'G2', 'INDEX(A1:A3,-0.5)'],
        ['IndexEmptyColumn', 'G2', 'INDEX(A1:A3,2,)'],
        ['IndexEmptyRow', 'G2', 'INDEX(A1:A3,,1)'],
        ['IndexArrayRow', 'G1', 'INDEX({1,2;3,4},2)'],
        ['MatchTypeTwo', 'G1', 'MATCH(2,{1,2,3},2)'],
        ['MatchTypeHalf', 'G1', 'MATCH(2,{1,2,3},0.5)'],
        ['MatchTypeNegativeHalf', 'G1', 'MATCH(2,{1,2,3},-0.5)'],
        ['MatchDescending', 'G1', 'MATCH(2,{3,2,1},-1)'],
        ['MatchDescendingBetween', 'G1', 'MATCH(2.5,{3,2,1},-1)'],
        ['MatchTwoDimensions', 'G1', 'MATCH(2,A1:B3,0)'],
        ['MatchTildeEnd', 'G1', 'MATCH("a~",{"a~","a"},0)'],
        ['MatchTildePlain', 'G1', 'MATCH("~x",{"x","~x"},0)'],
        ['VlookupEmptyFlag', 'G1', 'VLOOKUP(2,A1:B3,2,)'],
        ['VlookupEmptyFlagBetween', 'G1', 'VLOOKUP(2.5,A1:B3,2,)'],
        ['VlookupColumnFraction', 'G1', 'VLOOKUP(2,A1:B3,2.7)'],
        ['VlookupColumnBelowOne', 'G1', 'VLOOKUP(2,A1:B3,0.5)'],
        ['VlookupEmptyTextRow', 'G1', 'VLOOKUP(A9,{"","a"},1,TRUE)'],
        ['VlookupEmptyTextColumn', 'G1', 'VLOOKUP(A9,{"";"a"},1,TRUE)'],
        ['VlookupLogicalKeys', 'G1', 'VLOOKUP(TRUE,{FALSE,1;TRUE,2},2,FALSE)'],
      ] as const
    ).map(([name, ref, formula]): [string, Record<string, string | number | boolean>] => [
      name,
      {
        A1: 1,
        A2: 2,
        A3: 3,
        B1: 10,
        B2: 20,
        B3: 30,
        C1: 7,
        D1: 8,
        E1: 9,
        [ref]: `=${formula}`,
      },
    ]),
    // Task 6.2: an empty A9 through IFERROR, and a range fallback.
    ['CountIferrorValue', { A1: '=COUNT(IFERROR(A9,1))' }],
    ['CountIferrorFallback', { A1: '=COUNT(IFERROR(1/0,A9))' }],
    ['AverageIferrorValue', { A1: '=AVERAGE(IFERROR(A9,1))' }],
    ['AverageIferrorFallback', { A1: '=AVERAGE(IFERROR(1/0,A9))' }],
    ['SumIferrorFallbackRange', { A1: 1, A2: 2, A3: 4, C2: '=SUM(IFERROR(1/0,A1:A3))' }],
    // Task 6.4: VLOOKUP alone and inside SUM, COUNT, AVERAGE, and COUNTA. A reference source has
    // A1 = 1 and B1 = TRUE, "3", or no cell; an array source has no input.
    ...(
      [
        ['LogicalRef', 'A1:B1', { A1: 1, B1: true }],
        ['LogicalArray', '{1,TRUE}', {}],
        ['TextRef', 'A1:B1', { A1: 1, B1: '3' }],
        ['TextArray', '{1,"3"}', {}],
        ['EmptyRef', 'A1:B1', { A1: 1 }],
      ] as const
    ).flatMap(([source, table, inputs]) =>
      (['', 'SUM', 'COUNT', 'AVERAGE', 'COUNTA'] as const).map(
        (fn): [string, Record<string, string | number | boolean>] => {
          const lookup = `VLOOKUP(1,${table},2,FALSE)`;
          const prefix = fn ? fn[0] + fn.slice(1).toLowerCase() : '';
          return [
            `${prefix}Vlookup${source}`,
            { ...inputs, E1: fn ? `=${fn}(${lookup})` : `=${lookup}` },
          ];
        }
      )
    ),
    ['MatchEmptyType', { A1: '=MATCH(2.5,{1,2,3},)' }],
    [
      'IndexAreaDefault',
      { A1: 1, B1: 2, C1: 3, D1: 4, A2: 5, B2: 6, C2: 7, D2: 8, F1: '=SUM(INDEX((A1:B2,C1:D2)))' },
    ],
    [
      'IndexAreaPosition',
      {
        A1: 1,
        B1: 2,
        C1: 3,
        D1: 4,
        A2: 5,
        B2: 6,
        C2: 7,
        D2: 8,
        F1: '=SUM(INDEX((A1:B2,C1:D2),2,2))',
      },
    ],
  ];

  test.each(own)('%s holds the case alone, with its inputs', (name, cells) => {
    expect(sheetCells(name)).toEqual(cells);
    expect(CALC_SHEETS.find((s) => s.name === name)!.decides).toBeString();
  });

  test('no listed case appears on a sheet other than its own', () => {
    // `=A1:A3+1` and `=A1:A3` are each listed twice: once in C2 and once in C5.
    const listed = new Map<string, number>();
    for (const [, cells] of own)
      for (const value of Object.values(cells))
        if (typeof value === 'string' && value.startsWith('=') && value !== '=""')
          listed.set(value, (listed.get(value) ?? 0) + 1);
    const formulas = calcFormulaCells().map((cell) => `=${cell.formula}`);
    for (const [formula, count] of listed)
      expect([formula, formulas.filter((f) => f === formula).length]).toEqual([formula, count]);
  });

  test('the other listed cases: precedence, union and intersection, errors, names, doubles', () => {
    const formulas = new Set(calcFormulaCells().map((cell) => `${cell.sheet}!${cell.formula}`));
    for (const cell of [
      'Ops!-2^2',
      'Ops!2^3^2',
      'Ops!1+2*3',
      'Ops!1/0',
      'UnionIntersection!SUM((A1:A3,B1:B3 B2:C2))',
      'Refs!SUM(A1:B3 B2:C2)',
      'Refs!SUM(A1:A3 B1:B3)',
      'Refs!NoSheet!A1+1',
      'Refs!NoSuchName+1',
      'NameLocal!Rate*2',
      'NameBook!Rate*2',
      'NameBook!NameLocal!Rate*7',
      'NameBook!Total',
      'Doubles!0.1+0.2-0.3',
      'Doubles!0.1+0.2=0.3',
      'Doubles!123456789012345678',
      'Doubles!4503599627370497.5',
      'TwoErrors!#N/A+#VALUE!',
    ])
      expect(formulas.has(cell)).toBe(true);
  });

  test('the error cases hold stored error inputs and formulas that read them', () => {
    expect(sheetCells('Errors')).toEqual({
      A1: '#REF!',
      A2: '#NAME?',
      B1: '=A1',
      B2: '=A2',
      B3: '=A1+1',
      B4: '=A2+1',
      B5: '=#REF!',
      B6: '=#NAME?',
      C1: 1,
      C2: 2,
      D1: '=INDEX(C1:C2,3)',
      D2: '=D1',
      D3: '=D1+1',
      D4: '=OFFSET(C1,-1,0)',
      D5: '=D4',
    });
    const errors = cellsOf(open(committed)).filter((cell) => cell.sheet === 'Errors');
    expect(
      errors.filter((cell) => cell.hasV && cell.f === undefined).map((cell) => cell.ref)
    ).toEqual(['A1', 'C1', 'A2', 'C2']);
  });

  test('Ops!D9 stays free for the save check', () => {
    expect(CALC_SHEETS.find((s) => s.name === 'Ops')!.cells.some((cell) => cell.ref === 'D9')).toBe(
      false
    );
  });

  test('the names are scoped as design D4 needs', () => {
    const pkg = open(committed);
    const names = xmlPartOf(pkg, '/xl/workbook.xml')!.root;
    const defined = child(names, 'x:definedNames');
    const list = (defined?.children ?? []).flatMap((n) =>
      n.type === 'element' ? [[attr(n, 'name'), attr(n, 'localSheetId') ?? null, textOf(n)]] : []
    );
    const local = String(CALC_SHEETS.findIndex((s) => s.name === 'NameLocal'));
    expect(list).toEqual([
      ['Rate', local, 'NameLocal!$A$1'],
      ['Rate', null, 'NameBook!$A$1'],
      ['Total', null, 'SUM(NameBook!$A:$A)'],
      ['Amounts', null, 'NameBook!$A:$A'],
    ]);
  });
});
