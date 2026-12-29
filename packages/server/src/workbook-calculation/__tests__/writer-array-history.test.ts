/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { expect } from 'bun:test';
import { c, expected, row, session, workbook, type Expected } from './writer-functions';

const inputs = [
  {
    name: 'Inputs',
    rows:
      row(1, [c('A1', 1), c('B1', 2), c('C1', 4), c('D1', 'aa'), c('F1', 1)]) +
      row(2, [c('A2', 2), c('B2', 4), c('C2', 2), c('D2', 'ab'), c('F2', 0)]) +
      row(3, [c('A3', 3), c('B3', 6), c('C3', 1), c('D3', 'ba'), c('F3', 1)]) +
      row(4, [c('A4', 4), c('B4', 8), c('C4', 3), c('D4', 'bb'), c('F4', 0)]),
  },
];

function history(formula: string, before: Expected, after: Expected) {
  const book = session(workbook(formula, inputs));
  expect(book.ledger.published()).toBeNull();
  expect(book.stored()).toMatchObject({ kind: 'formula', text: formula, stored: expected(987654) });
  expect(book.run().diagnostic).toBeNull();
  expect(book.read()).toEqual(expected(before));
  book.edit('A2', { type: 'number', value: 4 });
  expect(book.run().diagnostic).toBeNull();
  expect(book.read()).toEqual(expected(after));
  book.undo();
  book.run();
  expect(book.read()).toEqual(expected(before));
  book.redo();
  book.run();
  expect(book.read()).toEqual(expected(after));
  const saved = book.save();
  expect(saved).toMatchObject({ incomplete: false, caches: 'current' });
  const fresh = session(saved.bytes);
  expect(fresh.stored()).toMatchObject({ kind: 'formula', text: formula, stored: expected(after) });
  expect(fresh.run({ kind: 'rebuild' }).diagnostic).toBeNull();
  expect(fresh.read()).toEqual(expected(after));
  fresh.dispose();
  book.dispose();
}

test('The SORT function keeps its indexed result current through the edit history', () => {
  history('INDEX(_xlfn.SORT(Inputs!C1:C4,1,-1),2,1)', 3, 3);
});

test('The SORTBY function keeps its indexed result current through the edit history', () => {
  history('INDEX(_xlfn.SORTBY(Inputs!A1:A4,Inputs!C1:C4,1),2,1)', 2, 4);
});

test('The UNIQUE function keeps its indexed result current through the edit history', () => {
  history('INDEX(_xlfn.UNIQUE(Inputs!A1:A4),3,1)', 3, 3);
});

test('The FILTER function keeps its indexed result current through the edit history', () => {
  history('INDEX(_xlfn.FILTER(Inputs!B1:B4,Inputs!F1:F4),2,1)', 6, 6);
});

test('The TRIMRANGE function keeps its indexed result current through the edit history', () => {
  history('INDEX(_xlfn.TRIMRANGE(Inputs!A1:A6),2,1)', 2, 4);
});

test('The CHOOSECOLS function keeps its indexed result current through the edit history', () => {
  history('INDEX(_xlfn.CHOOSECOLS(Inputs!A1:C4,3,1),2,2)', 2, 4);
});

test('The CHOOSEROWS function keeps its indexed result current through the edit history', () => {
  history('INDEX(_xlfn.CHOOSEROWS(Inputs!A1:B4,-1,2),2,1)', 2, 4);
});

test('The DROP function keeps its indexed result current through the edit history', () => {
  history('INDEX(_xlfn.DROP(Inputs!A1:B4,1),1,1)', 2, 4);
});

test('The EXPAND function keeps its indexed result current through the edit history', () => {
  history('INDEX(_xlfn.EXPAND(Inputs!A1:B2,3,3,19),3,2)', 19, 19);
});

test('The HSTACK function keeps its indexed result current through the edit history', () => {
  history('INDEX(_xlfn.HSTACK(Inputs!C1:C4,Inputs!A1:A4),2,2)', 2, 4);
});

test('The SEQUENCE function keeps its indexed result current through the edit history', () => {
  history('INDEX(_xlfn.SEQUENCE(2,3,8,-2),2,2)', 0, 0);
});

test('The TAKE function keeps its indexed result current through the edit history', () => {
  history('INDEX(_xlfn.TAKE(Inputs!A1:B4,-3),1,1)', 2, 4);
});

test('The TOCOL function keeps its indexed result current through the edit history', () => {
  history('INDEX(_xlfn.TOCOL(Inputs!A1:B4,0,TRUE),2,1)', 2, 4);
});

test('The TOROW function keeps its indexed result current through the edit history', () => {
  history('INDEX(_xlfn.TOROW(Inputs!A1:B4),1,3)', 2, 4);
});

test('The VSTACK function keeps its indexed result current through the edit history', () => {
  history('INDEX(_xlfn.VSTACK(Inputs!B1:B4,Inputs!A1:A4),6,1)', 2, 4);
});

test('The WRAPCOLS function keeps its indexed result current through the edit history', () => {
  history('INDEX(_xlfn.WRAPCOLS(Inputs!A1:A4,2),2,1)', 2, 4);
});

test('The WRAPROWS function keeps its indexed result current through the edit history', () => {
  history('INDEX(_xlfn.WRAPROWS(Inputs!A1:A4,2),1,2)', 2, 4);
});

test('The MUNIT function follows a change to the size of an identity matrix', () => {
  history('SUM(_xlfn.MUNIT(Inputs!A2))', 2, 4);
});

test('The SORT function keeps input order after an edit creates a tie', () => {
  history('INDEX(_xlfn._xlws.SORT(Inputs!A1:B4,1,-1),1,2)', 8, 4);
});

test('The SORTBY function keeps input order after an edit creates a tie', () => {
  history('INDEX(_xlfn.SORTBY(Inputs!B1:B4,Inputs!A1:A4),3,1)', 6, 4);
});
