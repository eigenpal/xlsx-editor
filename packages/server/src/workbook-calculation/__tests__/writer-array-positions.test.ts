/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { c, check, row } from './writer-functions';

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

test('The CHOOSECOLS function returns row 1 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.CHOOSECOLS(Inputs!A1:C2,3,1),1,1)', 4, inputs);
});

test('The CHOOSECOLS function returns row 1 and column 2 after a rebuild', () => {
  check('INDEX(_xlfn.CHOOSECOLS(Inputs!A1:C2,3,1),1,2)', 1, inputs);
});

test('The CHOOSECOLS function returns row 2 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.CHOOSECOLS(Inputs!A1:C2,3,1),2,1)', 2, inputs);
});

test('The CHOOSECOLS function returns row 2 and column 2 after a rebuild', () => {
  check('INDEX(_xlfn.CHOOSECOLS(Inputs!A1:C2,3,1),2,2)', 2, inputs);
});

test('The CHOOSEROWS function returns row 1 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.CHOOSEROWS(Inputs!A1:B3,-1,1),1,1)', 3, inputs);
});

test('The CHOOSEROWS function returns row 1 and column 2 after a rebuild', () => {
  check('INDEX(_xlfn.CHOOSEROWS(Inputs!A1:B3,-1,1),1,2)', 6, inputs);
});

test('The CHOOSEROWS function returns row 2 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.CHOOSEROWS(Inputs!A1:B3,-1,1),2,1)', 1, inputs);
});

test('The CHOOSEROWS function returns row 2 and column 2 after a rebuild', () => {
  check('INDEX(_xlfn.CHOOSEROWS(Inputs!A1:B3,-1,1),2,2)', 2, inputs);
});

test('The DROP function returns row 1 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.DROP(Inputs!A1:C3,1,-1),1,1)', 2, inputs);
});

test('The DROP function returns row 1 and column 2 after a rebuild', () => {
  check('INDEX(_xlfn.DROP(Inputs!A1:C3,1,-1),1,2)', 4, inputs);
});

test('The DROP function returns row 2 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.DROP(Inputs!A1:C3,1,-1),2,1)', 3, inputs);
});

test('The DROP function returns row 2 and column 2 after a rebuild', () => {
  check('INDEX(_xlfn.DROP(Inputs!A1:C3,1,-1),2,2)', 6, inputs);
});

test('The EXPAND function returns row 1 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.EXPAND(Inputs!A1:A2,2,2,33),1,1)', 1, inputs);
});

test('The EXPAND function returns row 1 and column 2 after a rebuild', () => {
  check('INDEX(_xlfn.EXPAND(Inputs!A1:A2,2,2,33),1,2)', 33, inputs);
});

test('The EXPAND function returns row 2 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.EXPAND(Inputs!A1:A2,2,2,33),2,1)', 2, inputs);
});

test('The EXPAND function returns row 2 and column 2 after a rebuild', () => {
  check('INDEX(_xlfn.EXPAND(Inputs!A1:A2,2,2,33),2,2)', 33, inputs);
});

test('The HSTACK function returns row 1 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.HSTACK(Inputs!A1:A2,Inputs!C1:C2),1,1)', 1, inputs);
});

test('The HSTACK function returns row 1 and column 2 after a rebuild', () => {
  check('INDEX(_xlfn.HSTACK(Inputs!A1:A2,Inputs!C1:C2),1,2)', 4, inputs);
});

test('The HSTACK function returns row 2 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.HSTACK(Inputs!A1:A2,Inputs!C1:C2),2,1)', 2, inputs);
});

test('The HSTACK function returns row 2 and column 2 after a rebuild', () => {
  check('INDEX(_xlfn.HSTACK(Inputs!A1:A2,Inputs!C1:C2),2,2)', 2, inputs);
});

test('The SEQUENCE function returns row 1 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.SEQUENCE(2,2,2,3),1,1)', 2, inputs);
});

test('The SEQUENCE function returns row 1 and column 2 after a rebuild', () => {
  check('INDEX(_xlfn.SEQUENCE(2,2,2,3),1,2)', 5, inputs);
});

test('The SEQUENCE function returns row 2 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.SEQUENCE(2,2,2,3),2,1)', 8, inputs);
});

test('The SEQUENCE function returns row 2 and column 2 after a rebuild', () => {
  check('INDEX(_xlfn.SEQUENCE(2,2,2,3),2,2)', 11, inputs);
});

test('The TAKE function returns row 1 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.TAKE(Inputs!A1:B4,-2,-1),1,1)', 6, inputs);
});

test('The TAKE function returns row 2 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.TAKE(Inputs!A1:B4,-2,-1),2,1)', 8, inputs);
});

test('The TOCOL function returns row 1 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.TOCOL(Inputs!A1:B2),1,1)', 1, inputs);
});

test('The TOCOL function returns row 2 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.TOCOL(Inputs!A1:B2),2,1)', 2, inputs);
});

test('The TOCOL function returns row 3 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.TOCOL(Inputs!A1:B2),3,1)', 2, inputs);
});

test('The TOCOL function returns row 4 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.TOCOL(Inputs!A1:B2),4,1)', 4, inputs);
});

test('The TOROW function returns row 1 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.TOROW(Inputs!A1:C2,0,TRUE),1,1)', 1, inputs);
});

test('The TOROW function returns row 1 and column 2 after a rebuild', () => {
  check('INDEX(_xlfn.TOROW(Inputs!A1:C2,0,TRUE),1,2)', 2, inputs);
});

test('The TOROW function returns row 1 and column 3 after a rebuild', () => {
  check('INDEX(_xlfn.TOROW(Inputs!A1:C2,0,TRUE),1,3)', 2, inputs);
});

test('The TOROW function returns row 1 and column 4 after a rebuild', () => {
  check('INDEX(_xlfn.TOROW(Inputs!A1:C2,0,TRUE),1,4)', 4, inputs);
});

test('The TOROW function returns row 1 and column 5 after a rebuild', () => {
  check('INDEX(_xlfn.TOROW(Inputs!A1:C2,0,TRUE),1,5)', 4, inputs);
});

test('The TOROW function returns row 1 and column 6 after a rebuild', () => {
  check('INDEX(_xlfn.TOROW(Inputs!A1:C2,0,TRUE),1,6)', 2, inputs);
});

test('The VSTACK function returns row 1 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.VSTACK(Inputs!A1:B1,Inputs!A3:B3),1,1)', 1, inputs);
});

test('The VSTACK function returns row 1 and column 2 after a rebuild', () => {
  check('INDEX(_xlfn.VSTACK(Inputs!A1:B1,Inputs!A3:B3),1,2)', 2, inputs);
});

test('The VSTACK function returns row 2 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.VSTACK(Inputs!A1:B1,Inputs!A3:B3),2,1)', 3, inputs);
});

test('The VSTACK function returns row 2 and column 2 after a rebuild', () => {
  check('INDEX(_xlfn.VSTACK(Inputs!A1:B1,Inputs!A3:B3),2,2)', 6, inputs);
});

test('The WRAPCOLS function returns row 1 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.WRAPCOLS(Inputs!A1:A3,2,0),1,1)', 1, inputs);
});

test('The WRAPCOLS function returns row 1 and column 2 after a rebuild', () => {
  check('INDEX(_xlfn.WRAPCOLS(Inputs!A1:A3,2,0),1,2)', 3, inputs);
});

test('The WRAPCOLS function returns row 2 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.WRAPCOLS(Inputs!A1:A3,2,0),2,1)', 2, inputs);
});

test('The WRAPCOLS function returns row 2 and column 2 after a rebuild', () => {
  check('INDEX(_xlfn.WRAPCOLS(Inputs!A1:A3,2,0),2,2)', 0, inputs);
});

test('The WRAPROWS function returns row 1 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.WRAPROWS(Inputs!A1:A3,2,0),1,1)', 1, inputs);
});

test('The WRAPROWS function returns row 1 and column 2 after a rebuild', () => {
  check('INDEX(_xlfn.WRAPROWS(Inputs!A1:A3,2,0),1,2)', 2, inputs);
});

test('The WRAPROWS function returns row 2 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.WRAPROWS(Inputs!A1:A3,2,0),2,1)', 3, inputs);
});

test('The WRAPROWS function returns row 2 and column 2 after a rebuild', () => {
  check('INDEX(_xlfn.WRAPROWS(Inputs!A1:A3,2,0),2,2)', 0, inputs);
});

test('The FILTER function returns row 1 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.FILTER(Inputs!A1:B4,Inputs!F1:F4),1,1)', 1, inputs);
});

test('The FILTER function returns row 1 and column 2 after a rebuild', () => {
  check('INDEX(_xlfn.FILTER(Inputs!A1:B4,Inputs!F1:F4),1,2)', 2, inputs);
});

test('The FILTER function returns row 2 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.FILTER(Inputs!A1:B4,Inputs!F1:F4),2,1)', 3, inputs);
});

test('The FILTER function returns row 2 and column 2 after a rebuild', () => {
  check('INDEX(_xlfn.FILTER(Inputs!A1:B4,Inputs!F1:F4),2,2)', 6, inputs);
});

test('The SORT function returns row 1 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.SORT(Inputs!C1:C3),1,1)', 1, inputs);
});

test('The SORT function returns row 2 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.SORT(Inputs!C1:C3),2,1)', 2, inputs);
});

test('The SORT function returns row 3 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.SORT(Inputs!C1:C3),3,1)', 4, inputs);
});

test('The SORTBY function returns row 1 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.SORTBY(Inputs!A1:A3,Inputs!C1:C3,-1),1,1)', 1, inputs);
});

test('The SORTBY function returns row 2 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.SORTBY(Inputs!A1:A3,Inputs!C1:C3,-1),2,1)', 2, inputs);
});

test('The SORTBY function returns row 3 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.SORTBY(Inputs!A1:A3,Inputs!C1:C3,-1),3,1)', 3, inputs);
});

test('The UNIQUE function returns row 1 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.UNIQUE(Inputs!F1:F4),1,1)', 1, inputs);
});

test('The UNIQUE function returns row 2 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.UNIQUE(Inputs!F1:F4),2,1)', 0, inputs);
});

test('The TRIMRANGE function returns row 1 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.TRIMRANGE(Inputs!A1:A6),1,1)', 1, inputs);
});

test('The TRIMRANGE function returns row 2 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.TRIMRANGE(Inputs!A1:A6),2,1)', 2, inputs);
});

test('The TRIMRANGE function returns row 3 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.TRIMRANGE(Inputs!A1:A6),3,1)', 3, inputs);
});

test('The TRIMRANGE function returns row 4 and column 1 after a rebuild', () => {
  check('INDEX(_xlfn.TRIMRANGE(Inputs!A1:A6),4,1)', 4, inputs);
});

test('The FILTER function supplies a fallback to a sum', () => {
  check('SUM(_xlfn.FILTER(Inputs!A1:A4,{0;0;0;0},12))', 12, inputs);
});
