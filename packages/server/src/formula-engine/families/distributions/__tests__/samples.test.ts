/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// CHITEST, FTEST and TTEST of the distributions family. Expected numbers are literals: a closed
// form within 1e-14 relative, a value whose text has 15 significant digits within 1e-13 relative,
// or the stated example of the subclause at its stated digits.
import { describe, test } from 'bun:test';
import { check, PROBES } from './eval';

const CLOSED = { rel: 1e-14 } as const;
const DIGITS15 = { rel: 1e-13 } as const;

describe('distributions family: CHITEST', () => {
  test('the example of 18.17.7.38 and closed forms of two degrees of freedom', () => {
    const cells = {
      A2: 58,
      B2: 35,
      A3: 11,
      B3: 25,
      A4: 10,
      B4: 23,
      A6: 45.35,
      B6: 47.65,
      A7: 17.56,
      B7: 18.44,
      A8: 16.09,
      B8: 16.91,
    };
    check([['CHITEST(A2:B4,A6:B8)', 0.000308, { abs: 5e-7 }]], cells);
    check([
      ['CHITEST({1,2},{1,2})', 1],
      // A statistic of 10 with 2 degrees of freedom (one row of 3) is e^-5; 20 with (2-1)(3-1)
      // = 2 degrees of freedom is e^-10.
      ['CHITEST({10,20,30},{20,20,20})', 0.006737946999085467, CLOSED],
      ['CHITEST({10;20;30},{20;20;20})', 0.006737946999085467, CLOSED],
      ['CHITEST({10,20,30;30,20,10},{20,20,20;20,20,20})', 4.5399929762484854e-5, CLOSED],
      ['CHITEST(A1:A5,A1:A5)', 1],
    ]);
  });

  test('different counts, zero and negative expected values, and data with no evidence', () => {
    check([
      // 18.17.7.38: a different number of data points is #N/A.
      ['CHITEST({1,2},{1,2,3})', '#N/A'],
      // A division by zero is #DIV/0! (18.17.3).
      ['CHITEST({1,2},{0,2})', '#DIV/0!'],
      ['CHITEST({1,#N/A},{1,2})', '#N/A'],
      ['CHITEST(Z5,{1})', '#N/A'],
      ['CHITEST({1,2},{1;2})', 'function-not-calculated CHITEST'],
      ['CHITEST({1},{1})', 'function-not-calculated CHITEST'],
      ['CHITEST({1,2},{-1,2})', 'function-not-calculated CHITEST'],
      ['CHITEST({1,"a"},{1,2})', 'function-not-calculated CHITEST'],
      ['CHITEST({1,TRUE},{1,2})', 'function-not-calculated CHITEST'],
      ['CHITEST((A1:A2,A4),A1:A3)', 'function-not-calculated CHITEST'],
      ['CHITEST(1,{1})', 'function-not-calculated CHITEST'],
    ]);
    // An empty cell in a range has no value to pair.
    check([['CHITEST(C1:C3,D1:D3)', 'function-not-calculated CHITEST']], {
      ...PROBES,
      C1: 1,
      C3: 2,
      D1: 1,
      D2: 1,
      D3: 2,
    });
  });
});

describe('distributions family: FTEST', () => {
  test('the example of 18.17.7.128, closed forms, and skipped values', () => {
    const cells = { D6: 6, D7: 7, D8: 9, D9: 15, D10: 21, E6: 20, E7: 28, E8: 31, E9: 38, E10: 40 };
    check([['FTEST(D6:D10,E6:E10)', 0.648317847, { abs: 5e-10 }]], cells);
    check([
      // Variances 1 and 7/3: F(2,2) gives P(F > 3/7) = 0.7, and the result is 2 · 0.3.
      ['FTEST({1,2,3},{1,2,4})', 0.6, CLOSED],
      ['FTEST({1,2,4},{1,2,3})', 0.6, CLOSED],
      ['FTEST({1,2,3},{1,2,3})', 1, CLOSED],
      // Text and logical values in an array or a reference are skipped (18.17.7.128).
      ['FTEST({1,2,3,"a",TRUE},{1,2,4})', 0.6, CLOSED],
      ['FTEST(A1:B5,A1:A5)', 1, CLOSED],
    ]);
  });

  test('unspecified results are refused, and errors stop the call', () => {
    check([
      ['FTEST({1},{1,2})', 'function-not-calculated FTEST'],
      ['FTEST(1,{1,2})', 'function-not-calculated FTEST'],
      ['FTEST({1,1},{1,2})', 'function-not-calculated FTEST'],
      ['FTEST("a",{1,2})', 'function-not-calculated FTEST'],
      ['FTEST({1,#N/A},{1,2})', '#N/A'],
      ['FTEST({1,2},Z5)', '#N/A'],
    ]);
  });
});

describe('distributions family: TTEST', () => {
  test('the example of 18.17.7.333, pooled and paired tests, tails and truncation', () => {
    const cells = {
      A2: 3,
      A3: 4,
      A4: 5,
      A5: 8,
      A6: 9,
      A7: 1,
      A8: 2,
      A9: 4,
      A10: 5,
      B2: 6,
      B3: 19,
      B4: 3,
      B5: 2,
      B6: 14,
      B7: 4,
      B8: 5,
      B9: 17,
      B10: 1,
    };
    check([['TTEST(A2:A10,B2:B10,2,1)', 0.196016, { abs: 5e-7 }]], cells);
    check([
      ['TTEST({1,2,3},{1,2,4},2,2)', 0.767643915238904, DIGITS15],
      ['TTEST({1,2,3},{1,2,4},1,2)', 0.383821957619452, DIGITS15],
      ['TTEST({1,2,3},{1,2,4},Z2,2)', 0.383821957619452, DIGITS15],
      ['TTEST({1,2,3},{1,2,4},Z3,2)', 0.767643915238904, DIGITS15],
      ['TTEST({1,2,3},{1,2,4},2.9,2.9)', 0.767643915238904, DIGITS15],
      // Paired differences 0, 0, -1: t = -1 with 2 degrees of freedom, two tails 1 - 1/√3.
      ['TTEST({1,2,3},{1,2,4},2,1)', 0.42264973081037427, CLOSED],
      ['TTEST({1,2,3},{1,2,4},2,Z2)', 0.42264973081037427, CLOSED],
      ['TTEST({1,2,3},{1,2,3},2,2)', 1, CLOSED],
    ]);
  });

  test('tails and test types outside the list, a zero standard error, and refused data', () => {
    check([
      // 18.17.7.333: tails other than 1 or 2, and a type other than 1, 2 or 3, are #NUM!.
      ['TTEST({1,2,3},{1,2,3},3,2)', '#NUM!'],
      ['TTEST({1,2,3},{1,2,3},2,4)', '#NUM!'],
      ['TTEST({1,2,3},{1,2,3},2,0)', '#NUM!'],
      ['TTEST({1,2,3},{1,2,3},Z4,2)', '#VALUE!'],
      ['TTEST({1,2,3},{1,2,3},2,Z5)', '#N/A'],
      // A standard error of 0 divides by zero (18.17.3).
      ['TTEST({1,2,3},{1,2,3},2,1)', '#DIV/0!'],
      ['TTEST({1,1,1},{2,2,2},2,2)', '#DIV/0!'],
      // Unequal variances give t² = 1/10 and 100/29 degrees of freedom.
      ['TTEST({1,2,3},{1,2,4},2,3)', 0.7700256383911762, CLOSED],
      ['TTEST({1,2,3},{1,2},2,1)', 'function-not-calculated TTEST'],
      ['TTEST({1},{1,2},2,2)', 'function-not-calculated TTEST'],
      ['TTEST({1,2,"a"},{1,2,3},2,2)', 'function-not-calculated TTEST'],
      ['TTEST(1,{1,2},2,2)', 'function-not-calculated TTEST'],
      ['TTEST({1,#N/A},{1,2},2,2)', '#N/A'],
    ]);
  });
});
