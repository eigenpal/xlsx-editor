/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.3.1.4 (x:c, CT_Cell), 18.3.1.40 (x:f, CT_CellFormula),
// 18.3.1.96 (x:v, ST_Xstring), 18.2.2 (x:calcPr, CT_CalcPr).
import { expect, test } from 'bun:test';
import { c, check, error, row, session, workbook } from './writer-functions';

const data = [
  {
    name: 'Inputs',
    rows:
      row(1, [c('A1', 'Group'), c('B1', 'Items'), c('C1', 'Group'), c('D1', 'Group')]) +
      row(2, [c('A2', 'A'), c('B2', 2), c('C2', 'A'), c('D2', 'B')]) +
      row(3, [c('A3', 'B'), c('B3', 7)]) +
      row(4, [c('A4', 'A'), c('B4', 4)]),
  },
];

// ECMA-376 Part 1, 18.17.7.77.
test('DAVERAGE selects group A by name', () => {
  check('DAVERAGE(Inputs!A1:B4,"Items",Inputs!C1:C2)', 3, data);
});
// ECMA-376 Part 1, 18.17.7.81.
test('DCOUNT selects group A by name', () => {
  check('DCOUNT(Inputs!A1:B4,"Items",Inputs!C1:C2)', 2, data);
});
// ECMA-376 Part 1, 18.17.7.82.
test('DCOUNTA selects group A by name', () => {
  check('DCOUNTA(Inputs!A1:B4,"Items",Inputs!C1:C2)', 2, data);
});
// ECMA-376 Part 1, 18.17.7.90.
test('DGET selects group B by name', () => {
  check('DGET(Inputs!A1:B4,"Items",Inputs!D1:D2)', 7, data);
});
// ECMA-376 Part 1, 18.17.7.92.
test('DMAX selects group A by name', () => {
  check('DMAX(Inputs!A1:B4,"Items",Inputs!C1:C2)', 4, data);
});
// ECMA-376 Part 1, 18.17.7.93.
test('DMIN selects group A by name', () => {
  check('DMIN(Inputs!A1:B4,"Items",Inputs!C1:C2)', 2, data);
});
// ECMA-376 Part 1, 18.17.7.97.
test('DPRODUCT selects group A by name', () => {
  check('DPRODUCT(Inputs!A1:B4,"Items",Inputs!C1:C2)', 8, data);
});
// ECMA-376 Part 1, 18.17.7.98.
test('DSTDEV selects group A by name', () => {
  check('DSTDEV(Inputs!A1:B4,"Items",Inputs!C1:C2)', Math.SQRT2, data);
});
// ECMA-376 Part 1, 18.17.7.99.
test('DSTDEVP selects group A by name', () => {
  check('DSTDEVP(Inputs!A1:B4,"Items",Inputs!C1:C2)', 1, data);
});
// ECMA-376 Part 1, 18.17.7.100.
test('DSUM selects group A by name', () => {
  check('DSUM(Inputs!A1:B4,"Items",Inputs!C1:C2)', 6, data);
});
// ECMA-376 Part 1, 18.17.7.102.
test('DVAR selects group A by name', () => {
  check('DVAR(Inputs!A1:B4,"Items",Inputs!C1:C2)', 2, data);
});
// ECMA-376 Part 1, 18.17.7.103.
test('DVARP selects group A by name', () => {
  check('DVARP(Inputs!A1:B4,"Items",Inputs!C1:C2)', 1, data);
});
// ECMA-376 Part 1, 18.17.7.261.
test('PRODUCT(2,3,4) gives 24', () => {
  check('PRODUCT(2,3,4)', 24, []);
});
// ECMA-376 Part 1, 18.17.7.310.
test('SUMSQ(3,4) gives 25', () => {
  check('SUMSQ(3,4)', 25, []);
});
// ECMA-376 Part 1, 18.17.7.309.
test('SUMPRODUCT({1,2},{5,6}) gives 17', () => {
  check('SUMPRODUCT({1,2},{5,6})', 17, []);
});
// ECMA-376 Part 1, 18.17.7.311.
test('SUMX2MY2({3,4},{1,2}) gives 20', () => {
  check('SUMX2MY2({3,4},{1,2})', 20, []);
});
// ECMA-376 Part 1, 18.17.7.312.
test('SUMX2PY2({3,4},{1,2}) gives 30', () => {
  check('SUMX2PY2({3,4},{1,2})', 30, []);
});
// ECMA-376 Part 1, 18.17.7.313.
test('SUMXMY2({3,4},{1,2}) gives 8', () => {
  check('SUMXMY2({3,4},{1,2})', 8, []);
});

// ECMA-376 Part 1, 18.17.7.90.
test('DGET switches between one record and several after a criterion edit', () => {
  const book = session(workbook('DGET(Inputs!A1:B4,"Items",Inputs!D1:D2)', data));
  try {
    book.run();
    expect(book.read()).toEqual({ kind: 'number', value: 7 });
    book.edit('D2', { type: 'string', value: 'A' });
    book.run();
    expect(book.read()).toEqual(error('#NUM!'));
    book.undo();
    book.run();
    expect(book.read()).toEqual({ kind: 'number', value: 7 });
    book.redo();
    book.run();
    expect(book.read()).toEqual(error('#NUM!'));
    const copy = session(book.save().bytes);
    try {
      expect(copy.stored()).toMatchObject({ stored: error('#NUM!') });
      copy.run({ kind: 'rebuild' });
      expect(copy.read()).toEqual(error('#NUM!'));
    } finally {
      copy.dispose();
    }
  } finally {
    book.dispose();
  }
});
