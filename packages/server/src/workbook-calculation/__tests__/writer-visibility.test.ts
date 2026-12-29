/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.7.305, x:row (CT_Row, 18.3.1.73), x:autoFilter
// (CT_AutoFilter, 18.3.1.2), x:filterColumn (CT_FilterColumn, 18.3.2.7),
// x:table (CT_Table, 18.5.1.2) and x:tableParts (CT_TableParts, 18.3.1.95).
import { expect, test } from 'bun:test';
import { buildXlsx, NS_X, REL_BASE } from '../../../../../scripts/fixtures/builder.ts';
import { GraphBudget } from '../budget';
import { c, row, expected, f, session, check, refuse, workbook } from './writer-functions';

const values = '<filters><filter val="keep"/></filters>';
const number = '<customFilters><customFilter operator="greaterThan" val="0"/></customFilters>';
const filter = (terms: string) =>
  '<autoFilter ref="A1:C5"><filterColumn colId="2">' + terms + '</filterColumn></autoFilter>';
const data = (text = false) =>
  row(1, [c('A1', 'Item'), c('B1', 'Amount'), c('C1', 'Use')]) +
  row(2, [c('A2', 'a'), c('B2', 2), c('C2', text ? 'KEEP' : 1)]) +
  row(3, [c('A3', 'b'), c('B3', 4), c('C3', text ? 'Keep' : 1)]) +
  row(4, [c('A4', 'c'), c('B4', 100), c('C4', text ? 'skip' : 0)], 'hidden="1"') +
  row(5, [c('A5', 'd'), c('B5', 6), c('C5', text ? 'keep' : 1)]) +
  row(6, [c('B6', 3)], 'hidden="true"');

function file(formula: string, table: boolean, attributes = 'ref="A1:C5"') {
  if (!table)
    return workbook(formula, [{ name: 'Inputs', rows: data(), beforeMerges: filter(number) }]);
  const xml =
    '<table xmlns="' +
    NS_X +
    '" id="1" name="Items" displayName="Items" ' +
    attributes +
    '>' +
    filter(values) +
    '<tableColumns count="3"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Amount"/><tableColumn id="3" name="Use"/></tableColumns></table>';
  return buildXlsx({
    calcPr: 'calcMode="manual" fullCalcOnLoad="1" calcCompleted="0"',
    sheets: [
      {
        name: 'Inputs',
        rows: data(true),
        afterMerges: '<tableParts count="1"><tablePart r:id="rIdT1"/></tableParts>',
        rels: [['rIdT1', REL_BASE + '/table', '../tables/table1.xml']],
      },
      { name: 'Result', rows: row(1, [f('A1', formula), f('B1', 'A1*2'), f('C1', 'Inputs!B6+3')]) },
    ],
    extraParts: [
      [
        'xl/tables/table1.xml',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml',
        new TextEncoder().encode(xml),
      ],
    ],
  });
}

for (const table of [false, true]) {
  const owner = table ? 'table' : 'worksheet';
  test(owner + ' filter key outside the sum invalidates the total before save', () => {
    const formula = 'SUBTOTAL(9,Inputs!B2:B6)';
    const book = session(file(formula, table));
    expect(book.run().result.complete).toBe(true);
    expect(book.read()).toEqual(expected(15));
    book.edit('C4', table ? { type: 'string', value: 'keep' } : { type: 'number', value: 1 });
    const unsettled = book.run();
    expect(unsettled.counts.invalidated).toBe(table ? 2 : 1);
    expect(unsettled.result.complete).toBe(false);
    expect(book.read()).toMatchObject({ kind: 'unsupported' });
    if (table) expect(book.read('B1')).toMatchObject({ kind: 'unsupported' });
    const saved = book.save();
    expect(saved.incomplete).toBe(true);
    const cold = session(saved.bytes);
    expect(cold.live().calc).toEqual({ fullCalcOnLoad: true, calcCompleted: false });
    // The last completed value survives the edit, marked stale for the next reader.
    expect(cold.stored()).toMatchObject({ text: formula, stored: expected(15) });
    expect(cold.run().result.complete).toBe(false);
    cold.dispose();
    book.undo();
    expect(book.run().result.complete).toBe(true);
    expect(book.read()).toEqual(expected(15));
    book.redo();
    expect(book.run().result.complete).toBe(false);
    book.dispose();
  });
  test(
    owner +
      ' filter hides the row independently of its current key when all hidden rows are skipped',
    () => {
      for (const formula of ['SUBTOTAL(109,Inputs!B2:B6)', '_xlfn.AGGREGATE(9,5,Inputs!B2:B6)']) {
        const book = session(file(formula, table));
        expect(book.run().result.complete).toBe(true);
        expect(book.read()).toEqual(expected(12));
        book.edit('C4', table ? { type: 'string', value: 'keep' } : { type: 'number', value: 1 });
        expect(book.run().counts.invalidated).toBe(table ? 2 : 1);
        expect(book.read()).toEqual(expected(12));
        book.edit('B5', { type: 'number', value: 13 });
        book.run();
        expect(book.read()).toEqual(expected(19));
        const saved = book.save();
        expect(saved.incomplete).toBe(false);
        const cold = session(saved.bytes);
        expect(cold.stored()).toMatchObject({ text: formula, stored: expected(19) });
        expect(cold.run().result.complete).toBe(true);
        expect(cold.read()).toEqual(expected(19));
        cold.dispose();
        book.dispose();
      }
    }
  );
}

test('an unproven filter result never supplies a completed total', () => {
  for (const terms of [
    '<top10 val="1"/>',
    '<customFilters/>',
    '<filters blank="maybe"/>',
    '<customFilters><customFilter val="1e-999"/></customFilters>',
  ])
    refuse('SUBTOTAL(9,Inputs!B2:B5)', 'function-not-calculated', [
      { name: 'Inputs', rows: data(), beforeMerges: filter(terms) },
    ]);
  for (const change of [
    { type: 'number', value: 0 },
    { type: 'formula', text: '1' },
  ] as const) {
    const book = session(file('SUBTOTAL(9,Inputs!B2:B5)', false));
    book.run();
    book.edit('C2', change);
    expect(book.run().result.complete).toBe(false);
    expect(book.save().incomplete).toBe(true);
    book.dispose();
  }
});

test('nested calls use parsed formula cells and ignore quoted function text', () => {
  const body = [
    {
      name: 'Inputs',
      rows:
        row(1, [c('B1', 10)]) +
        row(2, [f('B2', 'subtotal(9,B1)+1')]) +
        row(3, [f('B3', 'IF(TRUE,5,"SUBTOTAL(9,B1)")')]),
    },
  ];
  check('SUBTOTAL(9,Inputs!B1:B3)', 15, body);
  check('AGGREGATE(9,0,Inputs!B1:B3)', 15, body);
  check('AGGREGATE(9,4,Inputs!B1:B3)', 26, body);
});

test('the visit budget stops a total before it can publish any result', () => {
  const book = session(file('SUBTOTAL(9,Inputs!B2:B6)', false));
  const budget = new GraphBudget({ visits: 1 });
  expect(() => book.run(undefined, budget)).toThrow('work-limit');
  expect(book.ledger.published()).toBeNull();
  expect(book.run().result.complete).toBe(true);
  book.dispose();
});

test('a table filter must cover exactly the header and data rows in order', () => {
  const formula = 'SUBTOTAL(9,Inputs!B2:B6)';
  for (const attributes of [
    'ref="A1:C4"',
    'ref="A1:C6"',
    'ref="C5:A1"',
    'ref="A1:C5" headerRowCount="0"',
    'ref="A1:C5" totalsRowCount="1"',
  ]) {
    const book = session(file(formula, true, attributes));
    expect(book.run().result.complete).toBe(false);
    expect(book.save().incomplete).toBe(true);
    book.dispose();
  }
  const totals = session(file(formula, true, 'ref="A1:C6" totalsRowCount="1"'));
  expect(totals.run().result.complete).toBe(true);
  expect(totals.read()).toEqual(expected(15));
  totals.dispose();
});

test('a visit stop anywhere in the metadata scan or evaluation prevents publication', () => {
  for (const formula of ['SUBTOTAL(9,Inputs!B2:B6)', 'AGGREGATE(9,1,Inputs!B2:B6)']) {
    const bytes = file(formula, true);
    const reference = session(bytes);
    const meter = new GraphBudget();
    expect(reference.run(undefined, meter).result.complete).toBe(true);
    reference.dispose();
    for (let visits = 0; visits < meter.visits; visits++) {
      const book = session(bytes);
      const budget = new GraphBudget({ visits });
      expect(() => book.run(undefined, budget)).toThrow('work-limit');
      expect(book.ledger.published()).toBeNull();
      book.dispose();
    }
    const exact = session(bytes);
    expect(exact.run(undefined, new GraphBudget({ visits: meter.visits })).result.complete).toBe(
      true
    );
    expect(exact.read()).toEqual(expected(formula.startsWith('SUBTOTAL') ? 15 : 12));
    exact.dispose();
  }
}, 30_000);
