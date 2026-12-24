/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The one-sample functions of the statistical regression family through the `functions` of an
// evaluation. Each expected value is a literal from the subclause of ECMA-376 Part 1, 18.17.7
// (its rule or its example), or the plain arithmetic that the rule gives. The grid is in
// `eval.ts`; each formula is at S!H2, so a range of rows 1 to 3 meets row 2.
import { describe, expect, test } from 'bun:test';
import { expectAll, expectNear, value } from './eval';

const NOT = (name: string) => `function-not-calculated ${name}`;

describe('AVEDEV (18.17.7.17) and DEVSQ (18.17.7.89)', () => {
  test('the examples and the arithmetic of the rule', () => {
    expectNear([
      ['AVEDEV(-3.5,1.4,6.9,-4.5)', '4.075'],
      ['AVEDEV({-3.5,1.4,6.9,-4.5})', '4.075'],
      ['DEVSQ(5.6,8.2,9.2)', '6.906666667'],
      ['DEVSQ({5.6,8.2,9.2})', '6.906666667'],
      // A logical value written in the list counts: 1, 3 and 1.
      ['AVEDEV(1,3,TRUE)', 8 / 9],
      ['DEVSQ(1,3,TRUE)', 8 / 3],
    ]);
    expectAll([
      ['AVEDEV(1,3)', '1'],
      ['AVEDEV(A1:A5)', '2.4'],
      ['DEVSQ(A1:A5)', '40'],
      ['DEVSQ(2,2,2)', '0'],
      // The text of a number written in the list counts: 1, 3 and 5.
      ['DEVSQ(1,3,"5")', '8'],
    ]);
  });

  test('a reference or an array keeps its numbers only', () => {
    expectAll([
      // E1 is TRUE: ignored inside a reference.
      ['AVEDEV(E1:E3)', '0.5'],
      ['AVEDEV(Z2,3)', '0'],
      ['AVEDEV(1,Z3)', '0'],
      ['DEVSQ(C1:C3)', '2'],
      ['DEVSQ({1,TRUE,3})', '2'],
    ]);
  });

  test('errors, text and no number', () => {
    expectAll([
      ['AVEDEV(1,Z5)', '#N/A'],
      ['DEVSQ(F1:F3)', '#DIV/0!'],
      ['AVEDEV(1,"x")', '#VALUE!'],
      ['AVEDEV(Z1:Z4)', NOT('AVEDEV')],
      ['DEVSQ(Z4)', NOT('DEVSQ')],
    ]);
  });
});

describe('KURT (18.17.7.188) and SKEW (18.17.7.292)', () => {
  test('the examples and the arithmetic of the formula', () => {
    expectNear([
      ['KURT(10.5,12.4,19.4,23.2)', '-3.644621343'],
      ['KURT(10.5,{12.4,19.4},23.2)', '-3.644621343'],
      ['SKEW(3,4,5,2,3,4,5,6,4,7)', '0.359543071'],
      // n = 3, deviations -2, -1 and 3, s = sqrt(7): 3/2 * 18 / 7^(3/2).
      ['SKEW(1,2,6)', 27 / (7 * Math.sqrt(7))],
    ]);
    expectAll([
      ['KURT(A1:A5)', '-1.2'],
      ['KURT({1,2,3,4})', '-1.2'],
      ['KURT(1,3,"5",7)', '-1.2'],
      ['SKEW(A1:A5)', '0'],
      ['SKEW({1,2,3})', '0'],
    ]);
  });

  test('too few numbers and no deviation are unspecified', () => {
    expectAll([
      ['KURT(1,2,3)', NOT('KURT')],
      ['KURT(1,1,1,1)', NOT('KURT')],
      // Z2 is TRUE: ignored inside a reference, so three numbers remain.
      ['KURT(Z2,1,2,3)', NOT('KURT')],
      ['KURT(Z1:Z4)', NOT('KURT')],
      ['SKEW(1,2)', NOT('SKEW')],
      ['SKEW(2,2,2)', NOT('SKEW')],
      ['KURT(1,2,3,Z5)', '#N/A'],
    ]);
  });
});

describe('GEOMEAN (18.17.7.135) and HARMEAN (18.17.7.139)', () => {
  test('the examples and the arithmetic of the rule', () => {
    expectNear([
      ['GEOMEAN(10.5,5.3,2.9)', '5.444454702'],
      ['GEOMEAN(10.5,{5.3,2.9},"12")', '6.633780588'],
      ['GEOMEAN(A1:A5)', 945 ** 0.2],
      ['HARMEAN(4.6,5.8,8.3,7)', '6.124222'],
      ['HARMEAN(10.5,{5.3,2.9},"12")', '5.617360'],
      ['HARMEAN({1,2})', 4 / 3],
    ]);
    expectAll([
      ['GEOMEAN({2,8})', '4'],
      ['GEOMEAN(Z2,4)', '4'],
      ['HARMEAN(1,3)', '1.5'],
      ['HARMEAN(1,Z4)', '1'],
    ]);
  });

  test('a product past the double range uses logarithms', () => {
    expect(Number(value('GEOMEAN(1E200,1E200,1E200)')) / 1e200).toBeCloseTo(1, 12);
    expect(Number(value('GEOMEAN(1E-200,1E-200)')) / 1e-200).toBeCloseTo(1, 12);
  });

  test('a number of 0 or less, and no number', () => {
    expectAll([
      ['GEOMEAN(0,1)', '#NUM!'],
      ['GEOMEAN(-1,1)', '#NUM!'],
      ['HARMEAN(0,1)', '#NUM!'],
      ['HARMEAN(1,-2)', '#NUM!'],
      ['GEOMEAN(Z4)', NOT('GEOMEAN')],
      ['HARMEAN(Z1:Z4)', NOT('HARMEAN')],
      ['GEOMEAN(1,Z5)', '#N/A'],
    ]);
  });
});

describe('STDEV (18.17.7.299), STDEVP (18.17.7.301), VAR (18.17.7.338), VARP (18.17.7.340)', () => {
  test('the examples', () => {
    expectNear([
      ['STDEV(123,134,143,173,112,109)', '23.72902583'],
      ['STDEVP(123,134,143,173,112,109)', '21.66153785'],
      ['VAR(1202,1220,1323,1254,1302)', '2683.2'],
      ['VARP(1202,1220,1323,1254,1302)', '2146.56'],
      ['VAR(1,3,TRUE)', 4 / 3],
    ]);
  });

  test('the list includes logical values and the text of numbers', () => {
    expectAll([
      ['VAR(1,3)', '2'],
      ['VARP(1,3)', '1'],
      ['STDEVP(1,3)', '1'],
      ['VAR(1,3,"5")', '4'],
      ['VAR(A1:A5)', '10'],
      ['VARP(A1:A5)', '8'],
      ['VAR(2,2,2)', '0'],
      ['VARP(0.1,0.1,0.1)', '0'],
    ]);
  });

  test('a reference or an array keeps its numbers: errors are ignored too', () => {
    expectAll([
      ['VAR(E1:E3)', '0.5'],
      ['VAR(F1:F3)', '2'],
      ['VAR(Z5,1,3)', '2'],
      ['VAR({1,TRUE,3})', '2'],
      ['VAR(Z5,3)', '#DIV/0!'],
      ['STDEV(1)', '#DIV/0!'],
      ['VARP(Z4)', '#DIV/0!'],
      ['VAR(1,"x")', '#VALUE!'],
      ['VAR(1,#N/A)', '#N/A'],
    ]);
  });
});

describe('STDEVA (18.17.7.300), STDEVPA (18.17.7.302), VARA (18.17.7.339), VARPA (18.17.7.341)', () => {
  test('the examples', () => {
    expectNear([
      ['STDEVA(123,134,143,173,112,109)', '23.72902583'],
      ['STDEVPA(123,134,143,173,112,109)', '21.66153785'],
      ['VARA(1202,1220,1323,1254,1302)', '2683.2'],
      ['VARPA(1202,1220,1323,1254,1302)', '2146.56'],
    ]);
  });

  test('text written in the list evaluates as zero', () => {
    expectNear([
      ['VARA(1,3,"5")', 7 / 3],
      ['VARA(1,3,"x")', 7 / 3],
      ['STDEVA(1,3,"5")', Math.sqrt(7 / 3)],
      ['VARA({1,TRUE,3})', 4 / 3],
    ]);
    expectAll([
      ['VARA("x",3)', '4.5'],
      ['VARA(Z2,3)', '2'],
      ['VARPA(1,3)', '1'],
      ['VARA(A1:A5)', '10'],
    ]);
  });

  test('text in a reference or an array has two stated readings: not calculated', () => {
    // C1:C3 is 1, "a" and 3. The text is 0 or is ignored: a sample variance of 7/3 or of 2.
    for (const name of ['STDEVA', 'STDEVPA', 'VARA', 'VARPA'])
      expectAll([
        [`${name}(C1:C3)`, NOT(name)],
        [`${name}(Z4,1,3)`, NOT(name)],
        [`${name}(Z3,1,3)`, NOT(name)],
        [`${name}({1,"a",3})`, NOT(name)],
      ]);
  });

  test('empty cells, a small sample, and errors', () => {
    expectAll([
      ['VARA(Z1,3)', '#DIV/0!'],
      ['VARPA(Z1,3)', '0'],
      ['STDEVA(1)', '#DIV/0!'],
      ['VARPA(Z1)', '#DIV/0!'],
      ['VARA(Z5,1)', '#N/A'],
    ]);
  });
});

describe('TRIMMEAN (18.17.7.330)', () => {
  test('the example and the rounding of the excluded count', () => {
    expectNear([['TRIMMEAN({4,6,2,5,7,8,9},0.2)', 41 / 7]]);
    expectAll([
      ['TRIMMEAN({1,2,3,100},0.5)', '2.5'],
      // 4 * 0.4 = 1.6 rounds down to 0 points.
      ['TRIMMEAN({1,2,3,100},0.4)', '26.5'],
      ['TRIMMEAN({1,2,3,100},0)', '26.5'],
      ['TRIMMEAN(A1:A5,0.4)', '5'],
      ['TRIMMEAN(C1:C3,0)', '2'],
      ['TRIMMEAN(5,0)', '5'],
      ['TRIMMEAN({1,2,3},Z1)', '2'],
    ]);
  });

  test('the percent is the decimal that the formula shows', () => {
    const tens = '{1,2,3,4,5,6,7,8,9,20}';
    expectAll([
      [`TRIMMEAN(${tens},0.2)`, '5.5'],
      // 1-0.8 is below 0.2 in doubles: two points or none, so the call is not calculated.
      [`TRIMMEAN(${tens},1-0.8)`, NOT('TRIMMEAN')],
      // 2/7 of 7 points is 2 points, or none.
      ['TRIMMEAN({1,2,3,4,5,6,20},2/7)', NOT('TRIMMEAN')],
      // The rounding of 1/3 cannot change the count of 10 points: 3.33, so 2 points.
      [`TRIMMEAN(${tens},1/3)`, '5.5'],
    ]);
  });

  test('a percent outside 0 to 1, and an unstated data set', () => {
    expectAll([
      ['TRIMMEAN({1,2,3},1)', '#NUM!'],
      ['TRIMMEAN({1,2,3},-0.1)', '#NUM!'],
      ['TRIMMEAN({1,2,3},Z2)', '#NUM!'],
      ['TRIMMEAN({1,2,3},Y1:Y3)', '#NUM!'],
      ['TRIMMEAN({1,2,3},Z4)', '#VALUE!'],
      ['TRIMMEAN({1,2,3},Z5)', '#N/A'],
      ['TRIMMEAN(F1:F3,0)', '#DIV/0!'],
      ['TRIMMEAN(Z1:Z4,0.1)', NOT('TRIMMEAN')],
      ['TRIMMEAN("5",0)', NOT('TRIMMEAN')],
    ]);
  });
});
