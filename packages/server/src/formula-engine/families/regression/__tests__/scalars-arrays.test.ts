/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The scalar and array functions of the statistical regression family through the `functions`
// of an evaluation. Each expected value is a literal from the subclause of ECMA-376 Part 1,
// 18.17.7 (its rule or its example), or the plain arithmetic that the rule gives. An array
// result reads through INDEX, or gives its first item in one formula cell. The grid is in
// `eval.ts`; each formula is at S!H2, so a range of rows 1 to 3 meets row 2.
import { describe, expect, test } from 'bun:test';
import { expectAll, expectNear, run } from './eval';

const NOT = (name: string) => `function-not-calculated ${name}`;

describe('FISHER (18.17.7.122) and FISHERINV (18.17.7.123)', () => {
  test('the examples and the formula', () => {
    expectNear([
      ['FISHER(-0.43)', '-0.459896681'],
      ['FISHER(0.578)', '0.659454094'],
      ['FISHER(0.5)', Math.log(3) / 2],
      ['FISHERINV(0.578)', '0.521210269'],
      // The formula gives the opposite sign of the first example (see `scalars.ts`).
      ['FISHERINV(-0.43)', '-0.405321309'],
      ['FISHERINV(Z2)', (Math.exp(2) - 1) / (Math.exp(2) + 1)],
      ['FISHERINV(Z3)', (Math.exp(4) - 1) / (Math.exp(4) + 1)],
    ]);
    expectAll([
      ['FISHER(0)', '0'],
      ['FISHER(Z1)', '0'],
      ['FISHERINV(0)', '0'],
      ['FISHERINV(1000)', '1'],
    ]);
  });

  test('x outside -1 to 1, and values that are no number', () => {
    expectAll([
      ['FISHER(1)', '#NUM!'],
      ['FISHER(-1)', '#NUM!'],
      ['FISHER(Z2)', '#NUM!'],
      ['FISHER(Z3)', '#NUM!'],
      ['FISHER(Y1:Y3)', '#NUM!'],
      ['FISHER(Z4)', '#VALUE!'],
      ['FISHER(Z5)', '#N/A'],
      ['FISHERINV(Z4)', '#VALUE!'],
    ]);
  });
});

describe('PERMUT (18.17.7.250) and STANDARDIZE (18.17.7.298)', () => {
  test('the examples and truncation', () => {
    expectAll([
      ['PERMUT(8,2)', '56'],
      ['PERMUT(10,4)', '5040'],
      ['PERMUT(6,5)', '720'],
      ['PERMUT(5.9,2.9)', '20'],
      ['PERMUT(5,0)', '1'],
      ['PERMUT(Z3,2)', '2'],
      ['PERMUT(5,Z1)', '1'],
      ['PERMUT(5,Z2)', '5'],
      ['STANDARDIZE(5,3,2)', '1'],
      ['STANDARDIZE(Z1,3,2)', '-1.5'],
      ['STANDARDIZE(Z2,3,2)', '-1'],
      ['STANDARDIZE(5,3,Z2)', '2'],
    ]);
    expectNear([
      ['STANDARDIZE(42,40,1.5)', '1.333333333'],
      ['PERMUT(170,170)', 7.257415615307999e306],
    ]);
  });

  test('negative or too large arguments', () => {
    expectAll([
      ['PERMUT(2,5)', '#NUM!'],
      ['PERMUT(-1,0)', '#NUM!'],
      ['PERMUT(5,-1)', '#NUM!'],
      ['PERMUT(Z1,2)', '#NUM!'],
      ['PERMUT(171,171)', '#NUM!'],
      ['PERMUT(-0.5,0)', NOT('PERMUT')],
      ['PERMUT(5,Z4)', '#VALUE!'],
      ['PERMUT(Z5,2)', '#N/A'],
      ['STANDARDIZE(5,3,0)', '#NUM!'],
      ['STANDARDIZE(5,3,-1)', '#NUM!'],
      ['STANDARDIZE(5,3,Z4)', '#VALUE!'],
      ['STANDARDIZE(5,Z5,2)', '#N/A'],
    ]);
  });

  test('an integer part that the rounding of a product can change is not calculated', () => {
    expectAll([
      // 4.35*100 is 434.99999999999994: the integer is 434 or 435.
      ['PERMUT(4.35*100,1)', NOT('PERMUT')],
      ['PERMUT(500,4.35*100)', NOT('PERMUT')],
      ['PERMUT(435,1)', '435'],
      ['PERMUT(434.5,1)', '434'],
      // 3.0000000000000004 is 3 in both readings.
      ['PERMUT((0.1+0.2)*10,1)', '3'],
      // A negative count is #NUM! for each reading of the other argument.
      ['PERMUT(4.35*100,-1)', '#NUM!'],
    ]);
  });

  test('a large count stops at the overflow, not at the count', () => {
    const { value: v, steps } = run('PERMUT(1E9,1E9)');
    expect(v).toBe('#NUM!');
    expect(steps).toBeLessThan(1100);
  });
});

describe('LINEST (18.17.7.195) and LOGEST (18.17.7.199)', () => {
  test('the examples: one formula cell gives the first item, INDEX the others', () => {
    expectAll([
      ['LINEST({1,9,5,7},{0,4,2,3},,FALSE)', '2'],
      ['INDEX(LINEST({1,9,5,7},{0,4,2,3},,FALSE),1,2)', '1'],
      ['LINEST({2,4,6},{1,2,3},TRUE,FALSE)', '2'],
      ['LINEST({2,4,6})', '2'],
      ['LINEST({2,4,6},)', '2'],
      ['INDEX(LINEST({2,4,6},{1,2,3}),1,2)', '0'],
      ['INDEX(LOGEST({2,4,8},{1,2,3},FALSE),1,2)', '1'],
    ]);
    const ys = '{33100;47300;69000;102000;150000;220000}';
    const xs = '{11;12;13;14;15;16}';
    expectNear([
      [`INDEX(LOGEST(${ys},${xs},TRUE,FALSE),1,1)`, '1.463275628'],
      [`INDEX(LOGEST(${ys},${xs},TRUE,FALSE),1,2)`, '495.3047702'],
      // The logarithms of 2, 4 and 8 round, so the curve 2^x comes back within the last digits.
      ['LOGEST({2,4,8},{1,2,3})', 2],
      ['INDEX(LOGEST({2,4,8},{1,2,3}),1,2)', 1],
      ['INDEX(LOGEST({2,4,8},{1,2,3},FALSE),1,1)', 2],
      // Through the origin: sum(x y) / sum(x^2) = 34 / 14.
      ['INDEX(LINEST({3,5,7},{1,2,3},FALSE),1,1)', 34 / 14],
      ['LINEST({1,3,2},{1,2,3},Z1)', 13 / 14],
      ['LINEST({1,3,2},{1,2,3},0)', 13 / 14],
      // One variable in two dimensions: x 1 to 4, y 1, 2, 3, 5.
      ['INDEX(LINEST({1,2;3,5},{1,2;3,4}),1,1)', 1.3],
      ['INDEX(LINEST({1,2;3,5},{1,2;3,4}),1,2)', -0.5],
    ]);
  });

  test('the statistics of one variable with a constant', () => {
    // y 1, 3, 2 on x 1, 2, 3: m 0.5, b 1, residuals -0.5, 1, -0.5, sum((x - mx)^2) = 2.
    const at = (r: number, c: number) => `INDEX(LINEST({1,3,2},{1,2,3},TRUE,TRUE),${r},${c})`;
    expectNear([
      [at(1, 1), 0.5],
      [at(1, 2), 1],
      [at(2, 1), Math.sqrt(1.5 / 2)],
      [at(2, 2), Math.sqrt(1.5 * (1 / 3 + 4 / 2))],
      [at(3, 1), 0.25],
      [at(3, 2), Math.sqrt(1.5)],
      [at(4, 1), 0.5 / 1.5],
      [at(4, 2), 1],
      [at(5, 1), 0.5],
      [at(5, 2), 1.5],
    ]);
  });

  test('forms with no evidence are not calculated', () => {
    expectAll([
      ['LINEST({2,4,6},{1,2,3},TRUE,TRUE)', NOT('LINEST')],
      ['LINEST({1,3,2},{1,2,3},FALSE,TRUE)', NOT('LINEST')],
      ['LINEST({1,2},{1,2},TRUE,TRUE)', NOT('LINEST')],
      ['LOGEST({2,4,8},{1,2,3},TRUE,TRUE)', NOT('LOGEST')],
      ['LINEST({2,4,6},{1,1,1})', NOT('LINEST')],
      ['LINEST({1,2,3},{1,2})', NOT('LINEST')],
      // The same count in other dimensions: no evidence pairs them.
      ['LINEST({1,2,3},{1;2;3})', NOT('LINEST')],
      ['TREND({1,2,3,4},{1,2;3,4})', NOT('TREND')],
      ['LINEST({1;2;3},{1,2;3,4;5,6})', NOT('LINEST')],
      ['LINEST({1,2;3,5})', NOT('LINEST')],
      ['LINEST(C1:C3)', NOT('LINEST')],
      ['LINEST(D1:D3)', NOT('LINEST')],
      ['LINEST({2,4,6},{1,2,3},Z4)', NOT('LINEST')],
      ['LINEST({2,4,6},{1,2,3},Z5)', NOT('LINEST')],
      ['LOGEST({2,0,8},{1,2,3})', NOT('LOGEST')],
      ['LOGEST({2,-4,8},{1,2,3})', NOT('LOGEST')],
    ]);
  });

  test('errors in the sets', () => {
    expectAll([
      ['LINEST(F1:F3)', '#DIV/0!'],
      ['LOGEST({2,4,8},F1:F3)', '#DIV/0!'],
    ]);
  });
});

describe('TREND (18.17.7.328) and GROWTH (18.17.7.138)', () => {
  test('the fitted values at new x', () => {
    expectAll([
      ['TREND({2,4,6},{1,2,3},{4},TRUE)', '8'],
      ['TREND({2,4,6},{1,2,3},{4},)', '8'],
      ['TREND({2,4,6})', '2'],
      ['TREND({2,4,6},,{4})', '8'],
      ['INDEX(TREND({2,4,6},{1,2,3}),1,3)', '6'],
      ['TREND({1,3,2},{1,2,3},{4})', '3'],
      ['TREND({2,4,6},{1,2,3},{4},FALSE)', '8'],
      ['INDEX(TREND(B1:B5,A1:A5,A1:A2),2)', '4'],
      ['INDEX(TREND({2;4;6},{1;2;3},{4;5}),2)', '10'],
    ]);
    expectNear([
      ['TREND({1,3,2},{1,2,3},{4},FALSE)', 52 / 14],
      ['GROWTH({2,4,8},{1,2,3},{4},TRUE)', 16],
      ['GROWTH({2,4,8})', 2],
      ['INDEX(GROWTH({2,4,8},{1,2,3},{4,5}),2)', 32],
      // An omitted new-xs is {1, 2, 3}: the curve 0.5 * 2^x of x 2, 3, 4 gives 1 at x = 1.
      ['GROWTH({2,4,8},{2,3,4})', 1],
      ['INDEX(GROWTH({2,4,8},{2,3,4}),3)', 4],
    ]);
    const ys = '{33100;47300;69000;102000;150000;220000}';
    const xs = '{11;12;13;14;15;16}';
    expectNear([
      [`INDEX(GROWTH(${ys},${xs},{17;18}),1)`, '320196.72'],
      [`INDEX(GROWTH(${ys},${xs},{17;18}),2)`, '468536.05'],
    ]);
  });

  test('known-ys of 0 or less, and shapes with no evidence', () => {
    expectAll([
      ['GROWTH({2,-4,8},{1,2,3},{4})', '#NUM!'],
      ['GROWTH({2,0,8},{1,2,3},{4})', '#NUM!'],
      ['TREND({2,4,6},{1,2,3},{4;5})', NOT('TREND')],
      ['TREND({2;4;6},{1;2;3},{4,5})', NOT('TREND')],
      ['GROWTH({2,4,8},{1,2,3},{4;5})', NOT('GROWTH')],
      ['TREND({2,4,6},{1,1,1},{4})', NOT('TREND')],
      ['TREND({2,4,6},{1,2,3},{4},Z4)', NOT('TREND')],
      ['TREND({2,4,6},{1,2,3},D1:D3)', NOT('TREND')],
      ['TREND({2,4,6},{1,2,3},{4},Z5)', NOT('TREND')],
    ]);
  });
});

describe('FREQUENCY (18.17.7.127)', () => {
  const example = 'FREQUENCY({79,85,78,85,50,81,95,88,97},{70,79,89})';

  test('the example: a vertical array of one count more than the bins', () => {
    expectAll([
      [example, '1'],
      [`INDEX(${example},2)`, '2'],
      [`INDEX(${example},3)`, '4'],
      [`INDEX(${example},4)`, '2'],
      [`INDEX(${example},4,1)`, '2'],
      [`INDEX(${example},5)`, '#REF!'],
      ['FREQUENCY({1,2,3,4},{2})', '2'],
      ['INDEX(FREQUENCY({1,2,3,4},{2}),2)', '2'],
      ['INDEX(FREQUENCY(A1:A5,A1:A2),3)', '3'],
      ['INDEX(FREQUENCY(5,4),2)', '1'],
    ]);
  });

  test('no bins, no values, and ignored text', () => {
    expectAll([
      ['FREQUENCY({1,2,3},Z1)', '3'],
      ['FREQUENCY(Z1,{1,2})', '0'],
      ['INDEX(FREQUENCY(C1:C3,{2}),2)', '1'],
      ['INDEX(FREQUENCY(A:A,B:B),6)', '0'],
    ]);
  });

  test('values with no evidence are not calculated, and an error stops', () => {
    expectAll([
      ['FREQUENCY(E1:E3,{2})', NOT('FREQUENCY')],
      ['FREQUENCY({1,2,3},{3,1})', NOT('FREQUENCY')],
      ['FREQUENCY({1,2,3},{1,1})', NOT('FREQUENCY')],
      ['FREQUENCY({1,2,3},G1:G3)', NOT('FREQUENCY')],
      ['FREQUENCY(F1:F3,{2})', '#DIV/0!'],
    ]);
  });
});
