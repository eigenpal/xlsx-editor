/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Structured references through the writer. ECMA-376 Part 1: x:table (CT_Table, 18.5.1.2),
// x:tableColumn (CT_TableColumn, 18.5.1.3), the same-row rule of a calculated column
// (CT_TableFormula, 18.5.1.1), names without case (18.17.2.5), SUMIFS (18.17.7.308), SUBTOTAL
// (18.17.7.305), x:autoFilter (CT_AutoFilter, 18.3.1.2) and x:row (CT_Row, 18.3.1.73).
import { expect, test } from 'bun:test';
import { GraphBudget } from '../budget';
import { book, COLUMNS, records, tableXml } from './table-inputs';
import { c, error, expected, row, session, type Expected } from './writer-functions';

/** The result of each formula of both sheets, read from one run. */
type Book = ReturnType<typeof session>;
const TABLE_CELLS = ['D3', 'D4', 'D5', 'D6', 'B7', 'D7'];
const readAll = (b: Book, result: readonly string[]) => [
  ...TABLE_CELLS.map((ref) => [ref, b.read(ref, 'Inputs')]),
  ...result.map((ref) => [ref, b.read(ref)]),
];

/** An incremental run must give each value of a full rebuild of the same revision. */
function compareFresh(b: Book, result: readonly string[]) {
  const counts = b.run().counts;
  const values = readAll(b, result);
  const saved = b.save();
  expect(saved.incomplete).toBe(false);
  const fresh = session(saved.bytes);
  expect(fresh.ledger.published()).toBeNull();
  expect(fresh.run({ kind: 'rebuild' }).result.complete).toBe(true);
  expect(readAll(fresh, result)).toEqual(values);
  fresh.dispose();
  b.run({ kind: 'rebuild' });
  expect(readAll(b, result)).toEqual(values);
  return counts;
}

function values(
  formulas: Readonly<Record<string, readonly [string, Expected]>>,
  bytes?: Uint8Array
) {
  const entries = Object.entries(formulas);
  const texts = Object.fromEntries(entries.map(([ref, [text]]) => [ref, text]));
  const b = session(bytes ?? book(texts));
  b.run();
  for (const [ref, [text, value]] of entries)
    expect([text, b.read(ref)]).toEqual([text, expected(value)]);
  b.dispose();
}

test('each selection of rows and columns gives the cells of its table', () => {
  values({
    A1: ['SUM(Orders[Qty])', 14],
    B1: ['SUM(oRdErS[QTY])', 14],
    C1: ['SUM(Orders[[#Data],[Qty]])', 14],
    D1: ['COUNTA(Orders[])', 16],
    E1: ['COUNTA(Orders[#Data])', 16],
    F1: ['COUNTA(Orders[[#Headers],[Qty]:[Amount]])', 3],
    G1: ['Orders[[#Headers],[Price]]', 'Price'],
    H1: ['Orders[[#Totals],[Qty]]', 14],
    I1: ['ROWS(Orders[#All])', 6],
    J1: ['COLUMNS(Orders[[Qty]:[Amount]])', 3],
    K1: ['SUM(Orders[[Price]:[Qty]])', 50],
    L1: ['ROWS(Orders[[#Headers],[#Data],[Qty]])', 5],
    M1: ['ROWS(Orders[[#Data],[#Totals],[Qty]])', 5],
    N1: ['SUMIFS(Orders[Amount],Orders[Region],"north")', 54],
    O1: ['SUMPRODUCT(Orders[Qty],Orders[Price])', 140],
    P1: ['INDEX(Orders[Price],MATCH("East",Orders[Region],0))', 13],
    Q1: ['SUM(Orders[Qty]:Orders[Price])', 50],
    R1: ['SUM(Orders[Qty] Inputs!B4:B5)', 7],
    S1: ['XLOOKUP("South",Orders[Region],Orders[Price])', 7],
    T1: ['SUM(OFFSET(Orders[Qty],0,1))', 36],
    U1: ['SUM( Orders[ [#Data] , [Qty] ] )', 14],
    // One value from several cells: no row of the table meets this formula (18.17.2.4).
    V1: ['Orders[Qty]*1', error('#VALUE!')],
  });
});

test('a formula in a record reads its own row, and no imported result is an input', () => {
  const b = session(book({ A1: 'SUM(Orders[Amount])' }, { beside: { F10: '1+1' } }));
  // Nothing calculates on open: only the stored sentinel is there.
  expect(b.ledger.published()).toBeNull();
  expect(b.stored('D3', 'Inputs')).toMatchObject({ kind: 'formula', stored: expected(987654) });
  expect(b.run().result.complete).toBe(true);
  expect(TABLE_CELLS.map((ref) => b.read(ref, 'Inputs'))).toEqual(
    [10, 21, 44, 65, 14, 140].map(expected)
  );
  expect(b.read()).toEqual(expected(140));
  // A column with no row item meets the row of a formula beside the table (18.5.1.1).
  b.edit('F4', { type: 'formula', text: 'Orders[Qty]+Orders[@Price]' });
  b.run();
  expect(b.read('F4', 'Inputs')).toEqual(expected(10));
  b.dispose();
});

test('captions keep their spelling rules', () => {
  const columns = ["Net [EUR] #1 'a'", ' Padded ', 'Two\nlines', '@ rate'];
  const rows =
    row(
      2,
      columns.map((text, i) => c('ABCD'[i] + '2', text))
    ) + row(3, [c('A3', 1), c('B3', 2), c('C3', 4), c('D3', 8)]);
  const formulas = {
    A1: ["SUM(Orders[Net '[EUR'] '#1 ''a''])", 1],
    B1: ['SUM(Orders[ Padded ])', 2],
    C1: ['SUM(Orders[padded])', undefined],
    D1: ['SUM(Orders[TWO\nLINES])', 4],
    E1: ["SUM(Orders['@ rate])", 8],
  } as const;
  const b = session(
    book(Object.fromEntries(Object.entries(formulas).map(([k, [text]]) => [k, text])), {
      rows,
      tables: [
        tableXml({ ref: 'A2:D3', attributes: '', columns }).replace(
          'Two\nlines',
          'Two_x000a_lines'
        ),
      ],
    })
  );
  b.run();
  for (const [ref, [, value]] of Object.entries(formulas))
    if (value === undefined)
      expect(b.read(ref)).toMatchObject({ kind: 'unsupported', subject: 'structured-reference' });
    else expect(b.read(ref)).toEqual(expected(value));
  b.dispose();
});

const refusal = { kind: 'unsupported', reason: 'outside-subset', subject: 'structured-reference' };

test('a reference with no certain cells is refused, never guessed', () => {
  const texts = [
    'SUM(Missing[Qty])',
    'SUM(Orders[Missing])',
    'SUM([Qty])',
    'SUM([@Qty])',
    'SUM(Orders)',
    'Orders[@Qty]',
    'Orders[[#This Row],[Qty]]',
    'SUM(Orders[[Qty],[Price]])',
    'SUM(Orders[[Qty],[#Data]])',
    'SUM(Orders[[#All],[#Data],[Qty]])',
    'SUM(Orders[[#Headers],[#Totals],[Qty]])',
    'SUM(Orders[[#This Row],[#Totals],[Qty]])',
    'SUM(Orders[#Unknown])',
    'SUM(Orders[[Qty]:[Missing]])',
    'SUM(Orders[#Hea\u0111ers])',
    'SUM(Orders[[#Th\u0131s Row],[Qty]])',
    'SUM(INDIRECT("Orders[Qty]"))',
  ];
  const refs = texts.map((_, i) => String.fromCharCode(65 + i) + '1');
  const b = session(book(Object.fromEntries(refs.map((ref, i) => [ref, texts[i]!]))));
  expect(b.run().result.complete).toBe(false);
  for (const [i, ref] of refs.entries())
    expect([texts[i], b.read(ref)]).toMatchObject([texts[i], refusal]);
  // The table itself still calculates, and the copy marks the refused cells.
  expect(b.read('D7', 'Inputs')).toEqual(expected(140));
  const saved = b.save();
  expect(saved.incomplete).toBe(true);
  const copy = session(saved.bytes);
  expect(copy.live().calc.fullCalcOnLoad).toBe(true);
  copy.dispose();
  b.dispose();
});

test('a reference to another workbook does not reach a table of the same name', () => {
  for (const text of ['SUM([1]Inputs!Orders)', "SUM('[1]Inputs'!Orders)"]) {
    const b = session(book({ A1: text }));
    b.run();
    expect(b.read()).toMatchObject({ kind: 'unsupported', reason: 'outside-subset' });
    b.dispose();
  }
});

test('the current row needs a record row on the sheet of the table', () => {
  const b = session(book({ A1: '1' }, { beside: { F10: 'Orders[@Qty]' } }));
  b.edit('F2', { type: 'formula', text: 'Orders[@Qty]' });
  b.edit('F7', { type: 'formula', text: 'Orders[@Qty]' });
  b.edit('F6', { type: 'formula', text: 'Orders[@Qty]' });
  b.run();
  for (const ref of ['F2', 'F7', 'F10']) expect(b.read(ref, 'Inputs')).toMatchObject(refusal);
  expect(b.read('F6', 'Inputs')).toEqual(expected(5));
  b.dispose();
});

test('an uncertain table definition gives no area', () => {
  const second = (name: string, ref = 'F2:G3') =>
    tableXml({ name, ref, attributes: '', columns: ['Code', 'Rate'], id: 2 });
  const plain = tableXml();
  const wrapped =
    '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
    '<mc:Choice Requires="x" xmlns:x="urn:example:x"><tableColumns count="1"><tableColumn id="1" name="Qty"/></tableColumns></mc:Choice></mc:AlternateContent>';
  const cases: Readonly<Record<string, Parameters<typeof book>[1]>> = {
    'two tables of one name': { tables: [plain, second('ORDERS')] },
    'overlapping tables': { tables: [plain, second('Rates', 'D2:E3')] },
    'a workbook name': { definedNames: '<definedName name="orders">Inputs!$A$1</definedName>' },
    'a sheet name': {
      definedNames: '<definedName name="Orders" localSheetId="1">Inputs!$A$1</definedName>',
    },
    'a workbook name in a branch': {
      definedNames:
        '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
        '<mc:Choice Requires="n" xmlns:n="urn:example:n"><definedName name="Orders">Inputs!$A$1</definedName></mc:Choice></mc:AlternateContent>',
    },
    'a missing part': { tables: [plain, second('Rates')], missingPart: true },
    'an unreadable part': { tables: [plain, '<table'] },
    'a count of columns': { tables: [tableXml({ columns: ['Region', 'Qty', 'Price'] })] },
    'two captions without case': {
      tables: [tableXml({ columns: ['Region', 'Qty', 'QTY', 'Amount'] })],
    },
    'an external source': {
      tables: [tableXml({ attributes: 'totalsRowCount="1" tableType="queryTable"' })],
    },
    'an insert row': { tables: [tableXml({ attributes: 'insertRow="1"' })] },
    'two header rows': { tables: [tableXml({ attributes: 'headerRowCount="2"' })] },
    'a bad header count': { tables: [tableXml({ attributes: 'headerRowCount="-1"' })] },
    'a bad range': { tables: [tableXml({ ref: 'A:D' })] },
    'other columns in a branch': {
      tables: [
        tableXml({
          content:
            '<tableColumns count="4">' +
            COLUMNS.map((name, i) => `<tableColumn id="${i + 1}" name="${name}"/>`).join('') +
            '</tableColumns>' +
            wrapped,
        }),
      ],
    },
    'an unlisted table': { tableParts: '' },
  };
  for (const [name, options] of Object.entries(cases)) {
    const b = session(book({ A1: 'SUM(Orders[Qty])', B1: 'SUM(Inputs!B3:B6)' }, options));
    b.run();
    expect([name, b.read()]).toMatchObject([name, refusal]);
    // An ordinary reference to the same cells does not depend on the definition.
    expect([name, b.read('B1')]).toEqual([name, expected(14)]);
    b.dispose();
  }
});

test('a problem of a format or a filter keeps the area', () => {
  for (const attributes of ['totalsRowCount="1" dataDxfId="900"', 'totalsRowCount="1" id2="x"'])
    values(
      { A1: ['SUM(Orders[Qty])', 14] },
      book({ A1: 'SUM(Orders[Qty])' }, { tables: [tableXml({ attributes })] })
    );
});

test('a table without a header, records or totals refuses only the missing area', () => {
  const formulas = {
    A1: 'SUM(Orders[Qty])',
    B1: 'COUNTA(Orders[[#Headers],[Qty]])',
    C1: 'SUM(Orders[[#Totals],[Qty]])',
    D1: 'ROWS(Orders[#All])',
  };
  const read = (ref: string, attributes: string) => {
    const b = session(book(formulas, { tables: [tableXml({ ref, attributes })] }));
    b.run();
    const found = ['A1', 'B1', 'C1', 'D1'].map((at) => b.read(at));
    b.dispose();
    return found.map((v) => (v.kind === 'number' ? v.value : v.kind));
  };
  expect(read('A3:D6', 'headerRowCount="0"')).toEqual([14, 'unsupported', 'unsupported', 4]);
  expect(read('A2:D2', '')).toEqual(['unsupported', 1, 'unsupported', 1]);
  expect(read('A2:D6', '')).toEqual([14, 1, 'unsupported', 5]);
});

test('an edit calculates its readers only, and equals a full rebuild through undo and redo', () => {
  const refs = ['A1', 'B1', 'C1', 'D1'];
  const b = session(
    book({
      A1: 'SUMIFS(Orders[Amount],Orders[Region],"North")',
      B1: 'SUM(Orders[Price])',
      C1: 'IF(SUM(Orders[Qty])>20,Orders[[#Totals],[Amount]],0)',
      D1: 'SUM(Inputs!B8)',
    })
  );
  compareFresh(b, refs);
  expect(b.read()).toEqual(expected(54));
  // B3 reaches D3, B7, D7, A1 and C1. It does not reach D4 to D6, B1 or D1.
  b.edit('B3', { type: 'number', value: 12 });
  expect(b.run().counts.invalidated).toBe(5);
  expect([b.read(), b.read('C1')]).toEqual([104, 190].map(expected));
  compareFresh(b, refs);
  // An empty record cell can get its first value, and a formula can take its place.
  b.edit('B4', { type: 'empty' });
  b.edit('B4', { type: 'formula', text: 'Orders[@Price]*2' });
  compareFresh(b, refs);
  expect(b.read('D4', 'Inputs')).toEqual(expected(98));
  // Cells outside the table have no reader through the table.
  b.edit('B1', { type: 'number', value: 1 });
  expect(b.run().counts.invalidated).toBe(0);
  b.edit('A4', { type: 'string', value: 'NORTH' });
  compareFresh(b, refs);
  expect(b.read()).toEqual(expected(202));
  for (let i = 0; i < 5; i++) b.undo();
  compareFresh(b, refs);
  expect(b.read()).toEqual(expected(54));
  for (let i = 0; i < 5; i++) b.redo();
  compareFresh(b, refs);
  expect(b.read()).toEqual(expected(202));
  b.dispose();
});

test('a column that reads itself is circular, and a total outside the records is not', () => {
  const b = session(book({ A1: 'SUM(Orders[Amount])' }));
  b.edit('D3', { type: 'formula', text: 'SUM(Orders[Amount])' });
  b.run();
  expect(b.read('D3', 'Inputs')).toMatchObject({ reason: 'circular-reference' });
  expect(b.read()).toMatchObject({ kind: 'unsupported' });
  b.undo();
  b.run();
  expect(b.read()).toEqual(expected(140));
  b.dispose();
});

const regionFilter =
  '<filterColumn colId="0"><filters><filter val="North"/></filters></filterColumn>';
const filtered = (hidden: readonly number[]) =>
  book(
    {
      A1: 'SUBTOTAL(9,Orders[Amount])',
      B1: 'SUBTOTAL(109,Orders[Amount])',
      C1: 'SUM(Orders[Amount])',
      D1: 'SUBTOTAL(103,Orders[Region])',
      E1: 'SUMIFS(Orders[Amount],Orders[Region],"South")',
    },
    {
      rows: records(hidden),
      tables: [tableXml({ filter: `<autoFilter ref="A2:D6">${regionFilter}</autoFilter>` })],
    }
  );
const RESULTS = ['A1', 'B1', 'C1', 'D1', 'E1'];
const results = (b: Book) =>
  RESULTS.map((ref) => {
    const v = b.read(ref);
    return v.kind === 'number' ? v.value : v.kind;
  });

test('a stored filter leaves its hidden records out of a subtotal only', () => {
  const b = session(filtered([4, 6]));
  b.run();
  expect(results(b)).toEqual([54, 54, 140, 2, 21]);
  expect(b.read('B7', 'Inputs')).toEqual(expected(6));
  // A hidden record changes the sum, never the subtotal. A visible one changes both.
  b.edit('B4', { type: 'number', value: 10 });
  b.edit('B5', { type: 'number', value: 1 });
  compareFresh(b, RESULTS);
  expect(results(b)).toEqual([21, 21, 156, 2, 70]);
  b.undo();
  b.undo();
  compareFresh(b, RESULTS);
  expect(results(b)).toEqual([54, 54, 140, 2, 21]);
  // The hidden row now passes its filter, so its cause is not certain for function 9.
  b.edit('A4', { type: 'string', value: 'North' });
  b.run();
  expect(results(b)).toEqual(['unsupported', 54, 140, 2, 0]);
  b.dispose();
});

test('a row hidden by hand counts for function 9 and not for 109', () => {
  const b = session(
    book(
      { A1: 'SUBTOTAL(9,Orders[Amount])', B1: 'SUBTOTAL(109,Orders[Amount])' },
      { rows: records([4]) }
    )
  );
  b.run();
  expect([b.read(), b.read('B1')]).toEqual([140, 119].map(expected));
  compareFresh(b, ['A1', 'B1']);
  b.dispose();
});

test('a stopped run publishes no result of a table', () => {
  const bytes = book({ A1: 'SUM(Orders[Amount])' });
  const reference = session(bytes);
  const meter = new GraphBudget();
  reference.run(undefined, meter);
  reference.dispose();
  for (const limit of [
    { visits: Math.floor(meter.visits / 2) },
    { codeUnits: meter.codeUnits - 1 },
    { references: meter.references - 1 },
  ]) {
    const b = session(bytes);
    expect(() => b.run(undefined, new GraphBudget(limit))).toThrow('work-limit');
    expect(b.ledger.published()).toBeNull();
    expect(b.run().result.complete).toBe(true);
    expect(b.read()).toEqual(expected(140));
    b.dispose();
  }
});

test('an entered @ form is stored with its row item, and a formula of the file keeps its text', () => {
  const long = 'Orders[[#This Row],[Qty]]*Orders[[#This Row],[Price]]';
  const b = session(book({ A1: 'SUM(Orders[Amount])' }));
  b.edit('D3', { type: 'formula', text: 'Orders[@Qty]*Orders[@Price]' });
  b.edit('D6', { type: 'formula', text: '10*SUM(Orders[@[Qty]:[Price]])' });
  const texts = () =>
    ['D3', 'D4', 'D5', 'D6'].map((ref) => {
      const cell = b.stored(ref, 'Inputs');
      return cell.kind === 'formula' ? cell.text : cell.kind;
    });
  const edited = [
    long,
    long,
    'orders[@qty]*ORDERS[@price]',
    '10*SUM(Orders[[#This Row],[Qty]:[Price]])',
  ];
  expect(texts()).toEqual(edited);
  compareFresh(b, ['A1']);
  expect(b.read()).toEqual(expected(10 + 21 + 44 + 180));
  b.undo();
  b.undo();
  expect(texts()).toEqual([long, long, edited[2]!, long]);
  b.redo();
  b.redo();
  expect(texts()).toEqual(edited);
  b.run();
  const saved = b.save();
  b.dispose();
  // The saved copy holds the long form, and only the untouched formula of the file holds `@`.
  const copy = session(saved.bytes);
  expect(
    ['D3', 'D4', 'D5', 'D6'].map((ref) => {
      const cell = copy.stored(ref, 'Inputs');
      return cell.kind === 'formula' ? [cell.text, cell.stored] : cell.kind;
    })
  ).toEqual(edited.map((text, i) => [text, expected([10, 21, 44, 180][i]!)]));
  copy.dispose();
});
