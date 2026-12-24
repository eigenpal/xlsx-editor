/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { c, check, row, error, f } from './writer-functions';

// ECMA-376 Part 1, x:row (CT_Row, 18.3.1.73). The third worksheet row is manually hidden.
const data = [
  {
    name: 'Inputs',
    rows:
      [2, 4, 4, 6, 9, 11]
        .map((v, i) => row(i + 2, [c('B' + (i + 2), v)], i === 1 ? 'hidden="1"' : ''))
        .join('') +
      row(8, [f('B8', 'SUBTOTAL(9,B2:B7)')]) +
      row(9, [f('B9', '_xlfn.AGGREGATE(9,4,B2:B7)')]) +
      row(10, [c('B10', '#N/A', { t: 'e' })]),
  },
];

// ECMA-376 Part 1, 18.17.7.305.
test('The SUBTOTAL function uses selector 1 on a range with a hidden row', () => {
  check('SUBTOTAL(1,Inputs!B2:B8)', 6.0, data, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.305.
test('The SUBTOTAL function uses selector 2 on a range with a hidden row', () => {
  check('SUBTOTAL(2,Inputs!B2:B8)', 6, data, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.305.
test('The SUBTOTAL function uses selector 3 on a range with a hidden row', () => {
  check('SUBTOTAL(3,Inputs!B2:B8)', 6, data, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.305.
test('The SUBTOTAL function uses selector 4 on a range with a hidden row', () => {
  check('SUBTOTAL(4,Inputs!B2:B8)', 11, data, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.305.
test('The SUBTOTAL function uses selector 5 on a range with a hidden row', () => {
  check('SUBTOTAL(5,Inputs!B2:B8)', 2, data, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.305.
test('The SUBTOTAL function uses selector 6 on a range with a hidden row', () => {
  check('SUBTOTAL(6,Inputs!B2:B8)', 19008, data, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.305.
test('The SUBTOTAL function uses selector 7 on a range with a hidden row', () => {
  check('SUBTOTAL(7,Inputs!B2:B8)', 3.4058772731852804, data, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.305.
test('The SUBTOTAL function uses selector 8 on a range with a hidden row', () => {
  check('SUBTOTAL(8,Inputs!B2:B8)', 3.109126351029605, data, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.305.
test('The SUBTOTAL function uses selector 9 on a range with a hidden row', () => {
  check('SUBTOTAL(9,Inputs!B2:B8)', 36, data, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.305.
test('The SUBTOTAL function uses selector 10 on a range with a hidden row', () => {
  check('SUBTOTAL(10,Inputs!B2:B8)', 11.6, data, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.305.
test('The SUBTOTAL function uses selector 11 on a range with a hidden row', () => {
  check('SUBTOTAL(11,Inputs!B2:B8)', 9.666666666666666, data, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.305.
test('The SUBTOTAL function uses selector 101 on a range with a hidden row', () => {
  check('SUBTOTAL(101,Inputs!B2:B8)', 6.4, data, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.305.
test('The SUBTOTAL function uses selector 102 on a range with a hidden row', () => {
  check('SUBTOTAL(102,Inputs!B2:B8)', 5, data, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.305.
test('The SUBTOTAL function uses selector 103 on a range with a hidden row', () => {
  check('SUBTOTAL(103,Inputs!B2:B8)', 5, data, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.305.
test('The SUBTOTAL function uses selector 104 on a range with a hidden row', () => {
  check('SUBTOTAL(104,Inputs!B2:B8)', 11, data, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.305.
test('The SUBTOTAL function uses selector 105 on a range with a hidden row', () => {
  check('SUBTOTAL(105,Inputs!B2:B8)', 2, data, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.305.
test('The SUBTOTAL function uses selector 106 on a range with a hidden row', () => {
  check('SUBTOTAL(106,Inputs!B2:B8)', 4752, data, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.305.
test('The SUBTOTAL function uses selector 107 on a range with a hidden row', () => {
  check('SUBTOTAL(107,Inputs!B2:B8)', 3.646916505762094, data, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.305.
test('The SUBTOTAL function uses selector 108 on a range with a hidden row', () => {
  check('SUBTOTAL(108,Inputs!B2:B8)', 3.2619012860600183, data, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.305.
test('The SUBTOTAL function uses selector 109 on a range with a hidden row', () => {
  check('SUBTOTAL(109,Inputs!B2:B8)', 32, data, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.305.
test('The SUBTOTAL function uses selector 110 on a range with a hidden row', () => {
  check('SUBTOTAL(110,Inputs!B2:B8)', 13.3, data, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.305.
test('The SUBTOTAL function uses selector 111 on a range with a hidden row', () => {
  check('SUBTOTAL(111,Inputs!B2:B8)', 10.64, data, 1e-12);
});

test('The AGGREGATE function uses selector 1 on a range with a hidden row', () => {
  check('_xlfn.AGGREGATE(1,4,Inputs!B2:B7)', 6.0, data, 1e-12);
});

test('The AGGREGATE function uses selector 2 on a range with a hidden row', () => {
  check('_xlfn.AGGREGATE(2,4,Inputs!B2:B7)', 6, data, 1e-12);
});

test('The AGGREGATE function uses selector 3 on a range with a hidden row', () => {
  check('_xlfn.AGGREGATE(3,4,Inputs!B2:B7)', 6, data, 1e-12);
});

test('The AGGREGATE function uses selector 4 on a range with a hidden row', () => {
  check('_xlfn.AGGREGATE(4,4,Inputs!B2:B7)', 11, data, 1e-12);
});

test('The AGGREGATE function uses selector 5 on a range with a hidden row', () => {
  check('_xlfn.AGGREGATE(5,4,Inputs!B2:B7)', 2, data, 1e-12);
});

test('The AGGREGATE function uses selector 6 on a range with a hidden row', () => {
  check('_xlfn.AGGREGATE(6,4,Inputs!B2:B7)', 19008, data, 1e-12);
});

test('The AGGREGATE function uses selector 7 on a range with a hidden row', () => {
  check('_xlfn.AGGREGATE(7,4,Inputs!B2:B7)', 3.4058772731852804, data, 1e-12);
});

test('The AGGREGATE function uses selector 8 on a range with a hidden row', () => {
  check('_xlfn.AGGREGATE(8,4,Inputs!B2:B7)', 3.109126351029605, data, 1e-12);
});

test('The AGGREGATE function uses selector 9 on a range with a hidden row', () => {
  check('_xlfn.AGGREGATE(9,4,Inputs!B2:B7)', 36, data, 1e-12);
});

test('The AGGREGATE function uses selector 10 on a range with a hidden row', () => {
  check('_xlfn.AGGREGATE(10,4,Inputs!B2:B7)', 11.6, data, 1e-12);
});

test('The AGGREGATE function uses selector 11 on a range with a hidden row', () => {
  check('_xlfn.AGGREGATE(11,4,Inputs!B2:B7)', 9.666666666666666, data, 1e-12);
});

test('The AGGREGATE function uses selector 12 on a range with a hidden row', () => {
  check('_xlfn.AGGREGATE(12,4,Inputs!B2:B7)', 5, data, 1e-12);
});

test('The AGGREGATE function uses selector 13 on a range with a hidden row', () => {
  check('_xlfn.AGGREGATE(13,4,Inputs!B2:B7)', 4, data, 1e-12);
});

test('The AGGREGATE function uses selector 14 on a range with a hidden row', () => {
  check('_xlfn.AGGREGATE(14,4,Inputs!B2:B7,2)', 9, data, 1e-12);
});

test('The AGGREGATE function uses selector 15 on a range with a hidden row', () => {
  check('_xlfn.AGGREGATE(15,4,Inputs!B2:B7,2)', 4, data, 1e-12);
});

test('The AGGREGATE function uses selector 16 on a range with a hidden row', () => {
  check('_xlfn.AGGREGATE(16,4,Inputs!B2:B7,0.5)', 5, data, 1e-12);
});

test('The AGGREGATE function uses selector 17 on a range with a hidden row', () => {
  check('_xlfn.AGGREGATE(17,4,Inputs!B2:B7,2)', 5, data, 1e-12);
});

test('The AGGREGATE function uses selector 18 on a range with a hidden row', () => {
  check('_xlfn.AGGREGATE(18,4,Inputs!B2:B7,0.5)', 5, data, 1e-12);
});

test('The AGGREGATE function uses selector 19 on a range with a hidden row', () => {
  check('_xlfn.AGGREGATE(19,4,Inputs!B2:B7,2)', 5, data, 1e-12);
});

test('The AGGREGATE function uses option 0 with nested totals and an error', () => {
  check('AGGREGATE(9,0,Inputs!B2:B10)', error('#N/A'), data);
});

test('The AGGREGATE function uses option 1 with nested totals and an error', () => {
  check('AGGREGATE(9,1,Inputs!B2:B10)', error('#N/A'), data);
});

test('The AGGREGATE function uses option 2 with nested totals and an error', () => {
  check('AGGREGATE(9,2,Inputs!B2:B10)', 36, data);
});

test('The AGGREGATE function uses option 3 with nested totals and an error', () => {
  check('AGGREGATE(9,3,Inputs!B2:B10)', 32, data);
});

test('The AGGREGATE function uses option 4 with nested totals and an error', () => {
  check('AGGREGATE(9,4,Inputs!B2:B10)', error('#N/A'), data);
});

test('The AGGREGATE function uses option 5 with nested totals and an error', () => {
  check('AGGREGATE(9,5,Inputs!B2:B10)', error('#N/A'), data);
});

test('The AGGREGATE function uses option 6 with nested totals and an error', () => {
  check('AGGREGATE(9,6,Inputs!B2:B10)', 108, data);
});

test('The AGGREGATE function uses option 7 with nested totals and an error', () => {
  check('AGGREGATE(9,7,Inputs!B2:B10)', 104, data);
});

// ECMA-376 Part 1, 18.17.7.305.
test('The SUBTOTAL function omits nested subtotals', () => {
  check('SUBTOTAL(9,Inputs!B2:B8)', 36, data);
});

test('The AGGREGATE function omits both kinds of nested totals', () => {
  check('AGGREGATE(9,0,Inputs!B2:B9)', 36, data);
});

test('The AGGREGATE function keeps nested totals and omits hidden rows', () => {
  check('AGGREGATE(9,5,Inputs!B2:B9)', 104, data);
});

// ECMA-376 Part 1, 18.17.7.305.
test('The SUBTOTAL function returns a numeric error for an unknown selector', () => {
  check('SUBTOTAL(12,Inputs!B2:B8)', error('#NUM!'), data);
});
