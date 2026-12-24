/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Conditions and lookups over calculated decimals: calculation, save, reopen and correction of x:c,
// x:f and x:v (ECMA-376 Part 1, 18.3.1.4, 18.3.1.40 and 18.3.1.96). The committed case `Doubles!A2` of
// `fixtures/calculated.json` holds TRUE for 0.1+0.2=0.3, where the doubles give FALSE. A result that
// depends on that difference must refuse and keep the stored value.
import { expect, test } from 'bun:test';
import { c, check, expected, f, manual, refuse, row, session } from './writer-functions';

const data = [
  {
    name: 'Inputs',
    rows:
      row(1, [f('A1', '0.1+0.2'), c('B1', 100), f('C1', '4.35*100')]) +
      row(2, [c('A2', 0.3), c('B2', 50), c('C2', 435)]) +
      row(3, [c('A3', 9), c('B3', 7)]) +
      row(4, [f('A4', '0.7-0.4'), c('B4', 1000)]) +
      row(6, [c('A6', 0.1), f('B6', '0.1+0.2'), c('C6', 0.5)]) +
      row(7, [c('A7', 1), c('B7', 2), c('C7', 3)]),
  },
];

// ECMA-376 Part 1, 18.17.7.20, 18.17.7.21, 18.17.7.55, 18.17.7.56, 18.17.7.143, 18.17.7.202,
// 18.17.7.307 and 18.17.7.308.
for (const formula of [
  'SUMIF(Inputs!A1:A4,0.3,Inputs!B1:B4)',
  'SUMIFS(Inputs!B1:B4,Inputs!A1:A4,0.3)',
  'AVERAGEIF(Inputs!A1:A4,0.3,Inputs!B1:B4)',
  'AVERAGEIFS(Inputs!B1:B4,Inputs!A1:A4,0.3)',
  'COUNTIF(Inputs!A1:A4,0.3)',
  'COUNTIFS(Inputs!A1:A4,0.3)',
  'COUNTIF(Inputs!C1:C2,">=435")',
  'COUNTIF(Inputs!C1:C2,"<435")',
  'HLOOKUP(0.3,Inputs!A6:C7,2,FALSE)',
  'HLOOKUP(0.3,Inputs!A6:C7,2,TRUE)',
  'LOOKUP(0.3,Inputs!A6:C6,Inputs!A7:C7)',
])
  test(`${formula} refuses a calculated decimal with two readings`, () => {
    refuse(formula, 'function-not-calculated', data);
  });

test('a calculated decimal that cannot change the result stays calculated', () => {
  check('COUNTIF(Inputs!C1:C2,"<=435")', 2, data);
  check('SUMIF(Inputs!A1:A4,">1",Inputs!B1:B4)', 7, data);
  check('HLOOKUP(0.5,Inputs!A6:C7,2,FALSE)', 3, data);
  check('LOOKUP(0.4,Inputs!A6:C6,Inputs!A7:C7)', 2, data);
});

test('ROUND in the range gives the total, and undo makes it unresolved again', () => {
  const book = session(
    manual([
      ...data,
      {
        name: 'Result',
        rows: row(1, [
          f('A1', 'SUMIF(Inputs!A1:A4,0.3,Inputs!B1:B4)'),
          f('B1', 'SUM(Inputs!B1:B4)'),
        ]),
      },
    ])
  );
  book.run();
  expect(book.read()).toMatchObject({ kind: 'unsupported', subject: 'SUMIF' });
  // The refusal stays in its own cell.
  expect(book.read('B1')).toEqual(expected(1157));
  book.edit('A1', { type: 'formula', text: 'ROUND(0.1+0.2,2)' });
  book.edit('A4', { type: 'formula', text: 'ROUND(0.7-0.4,2)' });
  book.run();
  expect(book.read()).toEqual(expected(1150));
  expect(book.save().incomplete).toBe(false);
  book.undo();
  book.run();
  expect(book.read()).toMatchObject({ kind: 'unsupported', subject: 'SUMIF' });
  book.redo();
  book.run();
  expect(book.read()).toEqual(expected(1150));
  book.dispose();
});
