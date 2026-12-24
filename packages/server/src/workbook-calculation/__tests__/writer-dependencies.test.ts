/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.2.2 (x:calcPr, CT_CalcPr), 18.3.1.4 (x:c, CT_Cell),
// 18.3.1.40 (x:f, CT_CellFormula) and 18.3.1.96 (x:v, ST_Xstring).
import { expect, test } from 'bun:test';
import { GraphBudget } from '../budget';
import { c, error, expected, f, manual, refuse, row, session, workbook } from './writer-functions';

test('unsupported extension calls preserve the imported result and mark the copy incomplete', () => {
  for (const formula of [
    'MAXIFS(Inputs!B2:B7,Inputs!B2:B7,">0")',
    'MINIFS(Inputs!B2:B7,Inputs!B2:B7,">0")',
    'XLOOKUP(0,Inputs!B2:B7,Inputs!C2:C7)',
    'XMATCH(0,Inputs!B2:B7)',
  ]) {
    refuse(formula, 'function-not-calculated');
  }
});

const target = { kind: 'cell', sheet: 2, row: 0, col: 0 } as const;

function savedResult(book: ReturnType<typeof session>, formula: string, value: number) {
  const saved = book.save();
  expect(saved).toMatchObject({ incomplete: false, caches: 'current' });
  const clean = session(saved.bytes);
  expect(clean.live().calc).toEqual({ fullCalcOnLoad: false, calcCompleted: true });
  expect(clean.stored()).toMatchObject({ kind: 'formula', text: formula, stored: expected(value) });
  clean.run({ kind: 'rebuild' });
  expect(clean.read()).toEqual(expected(value));
  clean.dispose();
}

// ECMA-376 Part 1, 18.17.7.20, 18.17.7.21, 18.17.7.55, 18.17.7.56,
// 18.17.7.307 and 18.17.7.308. B4 changes from 2 to 10. C4 remains 9.
for (const [formula, before, after] of [
  ['COUNTIF(Inputs!B2:B7,">6")', 1, 2],
  ['COUNTIFS(Inputs!B2:B7,">6",Inputs!C2:C7,"<12")', 0, 1],
  ['SUMIF(Inputs!B2:B7,">6",Inputs!C2:C7)', 15, 24],
  ['AVERAGEIF(Inputs!B2:B7,">6",Inputs!C2:C7)', 15, 12],
  ['SUMIFS(Inputs!C2:C7,Inputs!B2:B7,">6",Inputs!A2:A7,"A*")', 0, 9],
  ['AVERAGEIFS(Inputs!C2:C7,Inputs!B2:B7,">4",Inputs!C2:C7,"<15")', 13, 11],
] as const) {
  test(formula + ' updates on an edit and both history operations', () => {
    const book = session(workbook(formula));
    book.run(target);
    expect(book.read()).toEqual(expected(before));
    book.edit('B4', { type: 'number', value: 10 });
    expect(book.ledger.cell('Result', 0, 0)).toMatchObject({
      state: 'stale',
      previous: expected(before),
    });
    expect(book.run().counts.invalidated).toBe(1);
    expect(book.read()).toEqual(expected(after));
    savedResult(book, formula, after);
    book.undo();
    book.run();
    expect(book.read()).toEqual(expected(before));
    book.redo();
    book.run();
    expect(book.read()).toEqual(expected(after));
    book.edit('C8', { type: 'number', value: 99 });
    expect(book.run().counts.evaluations).toBe(0);
    expect(book.read()).toEqual(expected(after));
    book.dispose();
  });
}

// ECMA-376 Part 1, 18.17.7.143. The chosen return cell starts empty.
test('HLOOKUP replaces an absent result and drops the old read after a new match', () => {
  const book = session(workbook('HLOOKUP(0,Rates!A1:E4,4,FALSE)'));
  book.run(target);
  expect(book.read()).toEqual(expected(0));
  book.edit('C4', { type: 'boolean', value: true }, 'Rates');
  book.run();
  expect(book.read()).toEqual(expected(true));
  book.edit('C4', { type: 'formula', text: '1/0' }, 'Rates');
  book.run(target);
  expect(book.read()).toEqual(error('#DIV/0!'));
  book.edit('D4', { type: 'number', value: 20 }, 'Rates');
  expect(book.run().counts.evaluations).toBe(0);
  book.edit('B1', { type: 'number', value: 0 }, 'Rates');
  book.run();
  expect(book.read()).toEqual(expected(true));
  book.edit('C4', { type: 'number', value: 77 }, 'Rates');
  expect(book.run().counts.evaluations).toBe(0);
  expect(book.read()).toEqual(expected(true));
  book.run({ kind: 'rebuild' });
  expect(book.read()).toEqual(expected(true));
  book.dispose();
});

// ECMA-376 Part 1, 18.17.7.39 and 18.17.7.202. The selector switches between two rows.
for (const [formula, before, after] of [
  ['CHOOSE(Inputs!B4,Inputs!C2,Inputs!C3)', 7, 5],
  ['LOOKUP(Inputs!B4,Rates!A1:E1,Inputs!C2:C6)', 9, 11],
] as const) {
  test(formula + ' replaces a selected read without retaining the old result', () => {
    const book = session(workbook(formula));
    const choice = formula.startsWith('CHOOSE');
    book.run();
    expect(book.read()).toEqual(expected(before));
    book.edit('B4', { type: 'number', value: choice ? 1 : 7 });
    book.run();
    expect(book.read()).toEqual(expected(after));
    book.edit(choice ? 'C3' : 'C4', { type: 'number', value: 100 });
    expect(book.run().counts.evaluations).toBe(0);
    book.edit(choice ? 'C2' : 'C5', { type: 'number', value: 21 });
    book.run();
    expect(book.read()).toEqual(expected(21));
    savedResult(book, formula, 21);
    book.dispose();
  });
}

// ECMA-376 Part 1, 18.17.7.174, 18.17.7.181, 18.17.7.186 and 18.17.7.334.
test('a blank, a number, numeric text and a formula error have distinct types', () => {
  const book = session(
    manual([
      { name: 'Inputs', rows: row(1, [c('B1', 17)]) },
      {
        name: 'Result',
        rows: row(1, [
          f('A1', 'ISBLANK(Inputs!A1)'),
          f('B1', 'ISNUMBER(Inputs!A1)'),
          f('C1', 'ISTEXT(Inputs!A1)'),
          f('D1', 'TYPE(Inputs!A1)'),
        ]),
      },
    ])
  );
  function verify(blank: boolean, number: boolean, text: boolean, type: number) {
    book.run();
    expect(['A1', 'B1', 'C1', 'D1'].map((ref) => book.read(ref))).toEqual(
      [blank, number, text, type].map(expected)
    );
  }
  verify(true, false, false, 1);
  book.edit('A1', { type: 'number', value: 0 });
  verify(false, true, false, 1);
  book.edit('A1', { type: 'string', value: '00' });
  verify(false, false, true, 2);
  book.edit('A1', { type: 'formula', text: '1/0' });
  verify(false, false, false, 16);
  book.undo();
  verify(false, false, true, 2);
  book.dispose();
});

// ECMA-376 Part 1, 18.17.7.55. A change to an unresolved criterion invalidates the old answer.
test('COUNTIF keeps a previous result stale after refusal and restores it on undo', () => {
  const formula = 'COUNTIF(Inputs!B2:B7,Inputs!E2)';
  const book = session(workbook(formula));
  book.edit('E2', { type: 'string', value: '>2' });
  book.run();
  expect(book.read()).toEqual(expected(3));
  book.edit('E2', { type: 'string', value: '>2.5' });
  expect(book.run().result.complete).toBe(false);
  expect(book.ledger.cell('Result', 0, 0)).toMatchObject({
    state: 'unsupported',
    previous: expected(3),
    result: { reason: 'text-conversion' },
  });
  const saved = book.save();
  expect(saved.incomplete).toBe(true);
  const reopened = session(saved.bytes);
  expect(reopened.live().calc).toEqual({ fullCalcOnLoad: true, calcCompleted: false });
  expect(reopened.stored()).toMatchObject({ kind: 'formula', text: formula });
  book.undo();
  book.run();
  expect(book.read()).toEqual(expected(3));
  reopened.dispose();
  book.dispose();
});

test('a work limit or cancellation leaves no partial result in the writer', () => {
  for (const formula of [
    'HLOOKUP(0,Rates!A1:E3,3,FALSE)',
    'COUNTIF(Inputs!A2:A7,"Al?")',
    'TYPE(Inputs!D4)',
  ]) {
    const book = session(workbook(formula));
    expect(() => book.run(undefined, new GraphBudget({ visits: 2 }))).toThrow('work-limit');
    expect(book.ledger.published()).toBeNull();
    const cancelled = new GraphBudget({}, AbortSignal.abort());
    expect(() => book.run(undefined, cancelled)).toThrow('cancelled');
    expect(book.ledger.published()).toBeNull();
    expect(book.run().result.complete).toBe(true);
    book.dispose();
  }
});
