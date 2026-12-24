/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The paired functions of the statistical regression family through the `functions` of an
// evaluation. Each expected value is a literal from the subclause of ECMA-376 Part 1, 18.17.7
// (its rule or its example), or the plain arithmetic that the rule gives. The grid is in
// `eval.ts`; each formula is at S!H2, so a range of rows 1 to 3 meets row 2.
import { describe, test } from 'bun:test';
import { expectAll, expectNear } from './eval';

const NOT = (name: string) => `function-not-calculated ${name}`;

describe('CORREL (18.17.7.49), PEARSON (18.17.7.247) and RSQ (18.17.7.283)', () => {
  test('the examples and exact lines', () => {
    expectNear([
      ['CORREL({2.532,5.621;2.1,3.4},{5.32,2.765;5.2,6.7})', '-0.714976'],
      ['PEARSON({9,7,5,3,1},{10,6,1,5,3})', '0.699378606'],
      ['RSQ({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})', '0.057950192'],
    ]);
    expectAll([
      ['CORREL({1,2,3},{2,4,6})', '1'],
      ['CORREL({1,2,3},{3,2,1})', '-1'],
      ['CORREL(A1:A5,B1:B5)', '1'],
      ['PEARSON({1,2,3},{2,4,6})', '1'],
      ['RSQ({2,4,6},{1,2,3})', '1'],
    ]);
  });

  test('positions pair: a position that both sets skip drops out', () => {
    expectAll([
      // C2 is text in both sets; D2 holds no cell in both.
      ['CORREL(C1:C3,C1:C3)', '1'],
      ['CORREL(D1:D3,D1:D3)', '1'],
      ['CORREL(A:A,B:B)', '1'],
      // One set holds a number where the other skips: no evidence pairs it.
      ['CORREL(C1:C3,A1:A3)', NOT('CORREL')],
      ['CORREL(D1:D3,A1:A3)', NOT('CORREL')],
      ['CORREL({1,2,3},{1;2;3})', NOT('CORREL')],
      // The unpaired number can be before, between or after the pairs, in either set.
      ['CORREL({"a",1,2},{1,2,3})', NOT('CORREL')],
      ['CORREL({1,2,3},{1,2,"a"})', NOT('CORREL')],
      ['CORREL(D1:D4,D1:D4)', '1'],
      ['CORREL(D1:D3,Z1:Z3)', NOT('CORREL')],
      // An error after an unpaired number, or in a set of another size, still stops the call.
      ['CORREL({"a",1,2},{1,2,#N/A})', '#N/A'],
      ['CORREL({1,2},{1,2,#N/A})', '#N/A'],
    ]);
  });

  test('no deviation, a different count, and no pair are unspecified', () => {
    expectAll([
      ['CORREL({1,1,1},{1,2,3})', NOT('CORREL')],
      ['CORREL({1,2,3},{4,4,4})', NOT('CORREL')],
      ['CORREL(1,2)', NOT('CORREL')],
      ['PEARSON({1,1,1},{1,2,3})', NOT('PEARSON')],
      ['RSQ({1,1,1},{1,2,3})', NOT('RSQ')],
      ['CORREL({1,2},{1,2,3})', NOT('CORREL')],
      ['PEARSON({1,2},{1,2,3})', NOT('PEARSON')],
      ['RSQ({1,2},{1,2,3})', NOT('RSQ')],
      ['RSQ(1,1)', NOT('RSQ')],
      ['CORREL(Z1:Z3,Z1:Z3)', NOT('CORREL')],
      ['CORREL(TRUE,{1})', NOT('CORREL')],
      ['CORREL(F1:F3,A1:A3)', '#DIV/0!'],
      ['PEARSON({1,2,3},Z5)', '#N/A'],
    ]);
  });
});

describe('SLOPE (18.17.7.294), INTERCEPT (18.17.7.170) and FORECAST (18.17.7.126)', () => {
  test('the examples and exact lines', () => {
    expectNear([
      ['SLOPE({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})', '0.305555556'],
      ['INTERCEPT({2,3,9,1,8},{6,5,11,7,5})', '0.048387097'],
      ['FORECAST(30,{6,7,9,15,21},{20,28,31,38,40})', '10.60725309'],
    ]);
    expectAll([
      ['SLOPE({2,4,6},{1,2,3})', '2'],
      ['SLOPE(B1:B5,A1:A5)', '1'],
      ['INTERCEPT({3,5,7},{1,2,3})', '1'],
      ['INTERCEPT(B1:B5,A1:A5)', '1'],
      ['FORECAST(4,{2,4,6},{1,2,3})', '8'],
    ]);
  });

  test('x reads as one number', () => {
    expectAll([
      ['FORECAST(Z1,{2,4,6},{1,2,3})', '0'],
      ['FORECAST(Z2,{2,4,6},{1,2,3})', '2'],
      ['FORECAST(Z3,{2,4,6},{1,2,3})', '4'],
      ['FORECAST(Y1:Y3,{2,4,6},{1,2,3})', '4'],
      ['FORECAST(Z4,{2,4,6},{1,2,3})', '#VALUE!'],
      ['FORECAST(Z5,{2,4,6},{1,2,3})', '#N/A'],
    ]);
  });

  test('a flat x, a different count, and the values written in the list', () => {
    expectAll([
      ['SLOPE({2,4,6},{1,1,1})', NOT('SLOPE')],
      ['INTERCEPT({3,5,7},{1,1,1})', '#DIV/0!'],
      ['FORECAST(4,{2,4,6},{1,1,1})', NOT('FORECAST')],
      ['FORECAST(4,{2,4},{1,2,3})', NOT('FORECAST')],
      ['SLOPE({1,2,3},{1,2})', NOT('SLOPE')],
      ['INTERCEPT({3,5},{1,2,3})', NOT('INTERCEPT')],
      ['FORECAST(4,Z1:Z3,Z1:Z3)', NOT('FORECAST')],
      // SLOPE includes a logical value and the text of a number written in the list.
      ['SLOPE("5",TRUE)', NOT('SLOPE')],
      ['SLOPE("5",#N/A)', '#N/A'],
      ['SLOPE("x",1)', '#VALUE!'],
      ['INTERCEPT(TRUE,1)', NOT('INTERCEPT')],
    ]);
  });
});

describe('STEYX (18.17.7.303) and COVAR (18.17.7.63)', () => {
  test('the examples and the arithmetic of the rule', () => {
    expectNear([
      ['STEYX({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})', '3.30571895'],
      ['COVAR({2.532,5.621;2.1,3.4},{5.32,2.765;5.2,6.7})', '-1.375374'],
      ['COVAR({1,2,3},{1,2,3})', 2 / 3],
      // Residuals -0.5, 1 and -0.5 from the line 1 + x / 2, over n - 2 = 1.
      ['STEYX({1,3,2},{1,2,3})', Math.sqrt(1.5)],
    ]);
    expectAll([
      ['STEYX({2,4,6},{1,2,3})', '0'],
      ['COVAR(A1:A5,A1:A5)', '8'],
      ['COVAR(A1:A5,B1:B5)', '8'],
    ]);
  });

  test('few pairs, a flat x, and a different count', () => {
    expectAll([
      ['STEYX({1,2},{1,2})', NOT('STEYX')],
      ['STEYX(1,1)', NOT('STEYX')],
      ['STEYX({1,2,3},{1,1,1})', NOT('STEYX')],
      ['STEYX({1,2,3},{1,2})', NOT('STEYX')],
      ['COVAR({1,2},{1,2,3})', NOT('COVAR')],
      ['COVAR(Z1:Z3,Z1:Z3)', NOT('COVAR')],
    ]);
  });
});

describe('PROB (18.17.7.260)', () => {
  test('the examples and the limits', () => {
    expectAll([
      ['PROB({0,1,2,3},{0.2,0.3,0.1,0.4},2)', '0.1'],
      ['PROB({0,1,2,3},{0.2,0.3,0.1,0.4},1,4)', '0.8'],
      ['PROB({1,2,3},{0.2,0.3,0.5},2,3)', '0.8'],
      ['PROB({1,2,3},{0.2,0.3,0.5},2)', '0.3'],
      ['PROB({1,2,3},{0.2,0.3,0.5},1,2)', '0.5'],
      ['PROB({1,2,3},{0.2,0.3,0.5},5)', '0'],
      // The exact sum of the doubles 0.1, 0.2 and 0.7 rounds to 1.
      ['PROB({1,2,3},{0.1,0.2,0.7},2)', '0.2'],
      ['PROB({1,2,3},{0.2,0.3,0.5},Z1,3)', '1'],
      ['PROB({1,2,3},{0.2,0.3,0.5},Z2,3)', '1'],
      ['PROB({1,2,3},{0.2,0.3,0.5},Z3,3)', '0.8'],
      ['PROB({1,2,3},{0.2,0.3,0.5},Y1:Y3,3)', '0.8'],
    ]);
  });

  test('rounded probabilities whose precision includes a sum of 1', () => {
    const equal = `{${Array.from({ length: 49 }, (_, i) => i + 1).join(',')}}`;
    const shares = `{${Array.from({ length: 49 }, () => String(1 / 49)).join(',')}}`;
    expectAll([
      // The decimal sum is 1, and the sum of the doubles is 1 - 2^-53.
      ['PROB({1,2,3},{0.35,0.57,0.08},1)', '0.35'],
      ['PROB({1,2,3},{0.35,0.57,0.08},3)', '0.08'],
      // All the probabilities: 1, not the sum of their doubles.
      ['PROB({1,2,3},{0.35,0.57,0.08},1,3)', '1'],
      [`PROB(${equal},${shares},1)`, String(1 / 49)],
      [`PROB(${equal},${shares},1,49)`, '1'],
      // Not 1 at the precision of the numbers, but 1 at 15 digits: the call is not calculated.
      ['PROB({1,2,3},{0.35,0.57,0.080000000000001},1)', NOT('PROB')],
      // A clear difference stays #NUM!.
      ['PROB({1,2,3},{0.35,0.57,0.07999999999},1)', '#NUM!'],
      ['PROB({1,2,3},{0.35,0.57,0.09},1)', '#NUM!'],
    ]);
  });

  test('probabilities, counts and limits outside the rules', () => {
    expectAll([
      ['PROB({1,2,3},{0.2,0.3,0.6},2)', '#NUM!'],
      ['PROB({1,2,3},{0,0.5,0.5},2)', '#NUM!'],
      ['PROB({1,2,3},{-0.5,0.5,1},2)', '#NUM!'],
      ['PROB({1,2},{0.2,0.3,0.5},2)', NOT('PROB')],
      ['PROB({1,2,3},{0.2,0.3,0.5},Z4,3)', '#VALUE!'],
      ['PROB({1,2,3},{0.2,0.3,0.5},Z5,3)', '#N/A'],
      ['PROB({1,2,3},{0.2,0.3,0.5},2,Z1)', NOT('PROB')],
      ['PROB({1,2,3},{0.2,0.3,0.5},2,)', NOT('PROB')],
      ['PROB({1,2,3},{0.2,"a",0.8},1)', NOT('PROB')],
      ['PROB(Z1:Z3,Z1:Z3,1)', NOT('PROB')],
    ]);
  });
});
