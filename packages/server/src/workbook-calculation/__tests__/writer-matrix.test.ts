/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { formatCellRef } from '@xlsx-editor.dev/core/store';
import { check, c, row, error, refuse } from './writer-functions';

const data = [
  {
    name: 'Inputs',
    rows:
      row(1, [c('A1', 3), c('B1', 6), c('C1', true)]) +
      row(2, [c('A2', 1), c('B2', 1), c('C2', 'text')]),
  },
];

// ECMA-376 Part 1, 18.17.7.207.
test('The MDETERM function calculates a square matrix', () => {
  check('MDETERM({3,6,1;1,1,0;3,10,2})', 1);
});

// ECMA-376 Part 1, 18.17.7.207.
test('The MDETERM function keeps a large single value', () => {
  check('MDETERM({1E308})', 1e308);
});

// ECMA-376 Part 1, 18.17.7.207.
test('The MDETERM function retains the product across exponents', () => {
  check('MDETERM({1E308,0;0,1E-308})', 0.9999999999999999);
});

// ECMA-376 Part 1, 18.17.7.207.
test('The MDETERM function preserves the row exchange sign', () => {
  check('MDETERM({0,1E308;1E-308,0})', -0.9999999999999999);
});

// ECMA-376 Part 1, 18.17.7.207.
test('The MDETERM function keeps the difference between large products', () => {
  check('MDETERM({100000000,100000001;99999999,100000000})', 1);
});

// ECMA-376 Part 1, 18.17.7.207.
test('The MDETERM function detects a rectangular input', () => {
  check('MDETERM({1,2,3;4,5,6})', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.207.
test('The MDETERM function reads a block of cells', () => {
  check('MDETERM(Inputs!A1:B2)', -3, data);
});

// ECMA-376 Part 1, 18.17.7.207.
test('The MDETERM function saves a zero for dependent rows', () => {
  check('MDETERM({2,4;6,12})', 0);
});

// ECMA-376 Part 1, 18.17.7.207.
test('The MDETERM function keeps one number as a single element', () => {
  check('MDETERM(7)', 7);
});

// ECMA-376 Part 1, 18.17.7.215.
test('The MINVERSE function reads one element of the inverse', () => {
  check('INDEX(MINVERSE({3,6;1,1}),1,2)', 2);
});

// ECMA-376 Part 1, 18.17.7.215.
test('The MINVERSE function can return the exact inverse of adjacent numbers', () => {
  check('INDEX(MINVERSE({1,1;1,1.0000000000000002}),1,1)', 4503599627370497);
});

// ECMA-376 Part 1, 18.17.7.215.
test('The MINVERSE function preserves the leading entry after cancellation', () => {
  check('INDEX(MINVERSE({100000000,100000001;99999999,100000000}),1,1)', 100000000);
});

// ECMA-376 Part 1, 18.17.7.215.
test('The MINVERSE function detects two rows and one column', () => {
  check('INDEX(MINVERSE({3;5}),1,1)', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.215.
test('The MINVERSE function combines an input range and a row selector', () => {
  check('INDEX(MINVERSE(Inputs!A1:B2),2,2)', -1, data);
});

// ECMA-376 Part 1, 18.17.7.215.
test('The MINVERSE function writes the reciprocal of one entry', () => {
  check('INDEX(MINVERSE({4}),1,1)', 0.25);
});

// ECMA-376 Part 1, 18.17.7.215.
test('The MINVERSE function accepts one numeric value', () => {
  check('INDEX(MINVERSE(2),1,1)', 0.5);
});

// ECMA-376 Part 1, 18.17.7.217.
// One column of quantities and one row of unit costs. Check the total and
// the last price without storing the 262,144 intermediate amounts.
function prices() {
  const rates = Array.from({ length: 512 }, (_, j) =>
    c(formatCellRef({ row: 0, col: j + 1 }), j + 1)
  );
  return [
    {
      name: 'Inputs',
      rows:
        row(1, [c('A1', 1), ...rates]) +
        Array.from({ length: 511 }, (_, j) => row(j + 2, [c('A' + (j + 2), j + 2)])).join(''),
    },
  ];
}

// ECMA-376 Part 1, 18.17.7.217 and 18.17.7.306.
test('MMULT saves the sum of a large integral product', () => {
  check('SUM(MMULT(Inputs!A1:A512,Inputs!B1:SS1))', 131328 * 131328, prices());
});

// ECMA-376 Part 1, 18.17.7.217 and 18.17.7.166.
test('MMULT saves one selected amount from a large integral product', () => {
  check('INDEX(MMULT(Inputs!A1:A512,Inputs!B1:SS1),512,512)', 512 * 512, prices());
});

// ECMA-376 Part 1, 18.17.7.217.
test('The MMULT function multiplies rectangular inputs', () => {
  check('INDEX(MMULT({3,6,1;1,1,0},{5,7;4,6;2,5}),1,2)', 62);
});

// ECMA-376 Part 1, 18.17.7.217.
test('The MMULT function sums products beyond the numeric range', () => {
  check('INDEX(MMULT({1E308,1,1E308},{2;1;-2}),1,1)', 1);
});

// ECMA-376 Part 1, 18.17.7.217.
test('The MMULT function counts the sum of two subnormal products', () => {
  check('INDEX(MMULT({1E-200,1E-200},{2E-124;2E-124}),1,1)', 5e-324);
});

// ECMA-376 Part 1, 18.17.7.217.
test('The MMULT function detects incompatible dimensions', () => {
  check('INDEX(MMULT({1;2},{3;4}),1,1)', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.217.
test('The MMULT function uses numeric cells as the left operand', () => {
  check('INDEX(MMULT(Inputs!A1:B2,{2;1}),1,1)', 12, data);
});

// ECMA-376 Part 1, 18.17.7.217.
test('The MMULT function writes the result of an inverse product', () => {
  check('INDEX(MMULT({3,6;1,1},MINVERSE({3,6;1,1})),2,2)', 1);
});

// ECMA-376 Part 1, 18.17.7.217.
test('The MMULT function accepts scalar factors', () => {
  check('INDEX(MMULT(2,3),1,1)', 6);
});

// ECMA-376 Part 1, 18.17.7.327.
test('The TRANSPOSE function turns columns into rows', () => {
  check('INDEX(TRANSPOSE({10,20,30}),3,1)', 30);
});

// ECMA-376 Part 1, 18.17.7.327.
test('The TRANSPOSE function preserves the last row of a rectangle', () => {
  check('INDEX(TRANSPOSE({1,2,3;4,5,6}),3,2)', 6);
});

// ECMA-376 Part 1, 18.17.7.327.
test('The TRANSPOSE function preserves an error at its new position', () => {
  check('INDEX(TRANSPOSE({1,#DIV/0!}),2,1)', error('#DIV/0!'));
});

// ECMA-376 Part 1, 18.17.7.327.
test('The TRANSPOSE function retains text from a range', () => {
  check('INDEX(TRANSPOSE(Inputs!A1:C2),3,2)', 'text', data);
});

// ECMA-376 Part 1, 18.17.7.327.
test('The TRANSPOSE function saves a logical value as a logical value', () => {
  check('INDEX(TRANSPOSE(Inputs!A1:C2),3,1)', true, data);
});

// ECMA-376 Part 1, 18.17.7.327.
test('The TRANSPOSE function accepts one value as a single element', () => {
  check('INDEX(TRANSPOSE(7),1,1)', 7);
});

// ECMA-376 Part 1, 18.17.7.327.
test('The TRANSPOSE function refuses a range with an empty cell', () => {
  refuse('AVERAGE(TRANSPOSE(Inputs!A1:D2))', 'function-not-calculated', data);
});

// ECMA-376 Part 1, 18.17.7.327.
test('The TRANSPOSE function refuses a scalar destination', () => {
  refuse('TRANSPOSE({1,2})', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.217.
test('The MMULT function refuses a scalar destination', () => {
  refuse('MMULT({1,2},{3;4})', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.215.
test('The MINVERSE function refuses a scalar destination', () => {
  refuse('MINVERSE({1,2;3,4})', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.215.
test('The MINVERSE function refuses a singular input', () => {
  refuse('INDEX(MINVERSE({1,2;2,4}),1,1)', 'function-not-calculated');
});
