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
  expect(book.ledger.cell('Result', 0, 0)).toMatchObject({
    state: 'stale',
    previous: expected(before),
  });
  expect(book.run().counts.invalidated).toBe(1);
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

test('The MAXIFS function updates a stored result after an edit and both history operations', () => {
  history('_xlfn.MAXIFS(Inputs!A1:A4,Inputs!B1:B4,"<6")', 2, 4);
});

test('The MINIFS function updates a stored result after an edit and both history operations', () => {
  history('_xlfn.MINIFS(Inputs!A1:A4,Inputs!B1:B4,">2")', 2, 3);
});

test('The XLOOKUP function updates a stored result after an edit and both history operations', () => {
  history('_xlfn.XLOOKUP(4,Inputs!B1:B4,Inputs!A1:A4)', 2, 4);
});

test('The XMATCH function updates a stored result after an edit and both history operations', () => {
  history('_xlfn.XMATCH(4,Inputs!A1:A4)', 4, 2);
});

test('The IFNA function updates a stored result after an edit and both history operations', () => {
  history('_xlfn.IFNA(#N/A,Inputs!A2)', 2, 4);
});

test('The IFS function updates a stored result after an edit and both history operations', () => {
  history('_xlfn.IFS(Inputs!A2=2,12,Inputs!A2=4,24)', 12, 24);
});

test('The SWITCH function updates a stored result after an edit and both history operations', () => {
  history('_xlfn.SWITCH(Inputs!A2,1,7,2,8,4,9,0)', 8, 9);
});

test('The XOR function updates a stored result after an edit and both history operations', () => {
  history('_xlfn.XOR(Inputs!A2=2,TRUE)', false, true);
});
