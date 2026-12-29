/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The chi-squared calls of the extra-tests family. Each expected number comes from a closed form of
// the chi-squared distribution that is independent of the code under test:
//
// - 1 degree of freedom: F(x) = erf(√(x/2)), 1 - F(x) = erfc(√(x/2)), f(x) = e^(-x/2)/√(2πx).
// - 2 degrees of freedom: F(x) = 1 - e^(-x/2), f(x) = e^(-x/2)/2, so the inverses are
//   -2 ln(1 - p) and -2 ln p.
// - An even k: 1 - F(x) = e^(-y) Σ_{j<k/2} y^j/j! and F(x) = e^(-y) Σ_{j>=k/2} y^j/j!, y = x/2,
//   each a sum of positive terms. 4 degrees of freedom: f(x) = x e^(-x/2)/4.
import { describe, test } from 'bun:test';
import { check, type Rule } from './eval';

/** A value from a closed form, within 1E-13 of it. */
const CLOSED: Rule = { rel: 1e-13 };

describe('extra-tests family: CHISQ.DIST and CHISQ.DIST.RT', () => {
  test('the cumulative distribution and the right tail', () => {
    check([
      ['CHISQ.DIST(0.5,1,TRUE)', 0.5204998778130465, CLOSED],
      ['CHISQ.DIST(1E-9,2,TRUE)', 4.99999999875e-10, CLOSED],
      ['CHISQ.DIST(1,20,TRUE)', 1.709670029348903e-10, CLOSED],
      ['CHISQ.DIST(12,10,TRUE)', 0.7149434996833688, CLOSED],
      ['CHISQ.DIST(0,3,TRUE)', '0'],
      // degrees-freedom is truncated: 10.7 is 10.
      ['CHISQ.DIST(12,10.7,TRUE)', 0.7149434996833688, CLOSED],
      ['CHISQ.DIST.RT(30,1)', 4.320463057827493e-8, CLOSED],
      ['CHISQ.DIST.RT(150,100)', 0.000903932042354009, CLOSED],
      ['CHISQ.DIST.RT(0,4)', 1, CLOSED],
    ]);
  });

  test('the density, and its value at 0', () => {
    check([
      ['CHISQ.DIST(0.5,1,FALSE)', 0.43939128946772243, CLOSED],
      ['CHISQ.DIST(3,2,FALSE)', 0.11156508007421491, CLOSED],
      ['CHISQ.DIST(3,4,FALSE)', 0.16734762011132237, CLOSED],
      ['CHISQ.DIST(0,2,FALSE)', 0.5, CLOSED],
      ['CHISQ.DIST(0,3,FALSE)', '0'],
      // The density of 1 degree of freedom is not finite at 0.
      ['CHISQ.DIST(0,1,FALSE)', '#NUM!'],
    ]);
  });

  test('domains and errors', () => {
    check([
      ['CHISQ.DIST(-0.1,2,TRUE)', '#NUM!'],
      ['CHISQ.DIST(1,0.9,TRUE)', '#NUM!'],
      ['CHISQ.DIST(1,1E+10,TRUE)', 0, { abs: 1e-300 }],
      ['CHISQ.DIST(1,2E+10,TRUE)', '#NUM!'],
      ['CHISQ.DIST(Z4,1,TRUE)', '#VALUE!'],
      ['CHISQ.DIST(1,1,Z3)', 'text-conversion'],
      ['CHISQ.DIST(Z4,Z5,TRUE)', '#N/A'],
      ['CHISQ.DIST(Z4,1,Z5)', '#N/A'],
      ['CHISQ.DIST.RT(-1,2)', '#NUM!'],
      ['CHISQ.DIST.RT(1,0)', '#NUM!'],
      ['CHISQ.DIST.RT(1,2E+10)', '#NUM!'],
      ['CHISQ.DIST.RT(Z5,Z4)', '#N/A'],
    ]);
  });
});

describe('extra-tests family: CHISQ.INV and CHISQ.INV.RT', () => {
  test('the inverses of each tail', () => {
    check([
      ['CHISQ.INV(1E-12,2)', 2.000000000001e-12, CLOSED],
      ['CHISQ.INV(0.95,2)', 5.99146454710798, CLOSED],
      ['CHISQ.INV.RT(1E-50,2)', 230.25850929940458, CLOSED],
      ['CHISQ.INV.RT(0.05,2)', 5.99146454710798, CLOSED],
      // degrees-freedom is truncated: 2.5 is 2.
      ['CHISQ.INV(0.95,2.5)', 5.99146454710798, CLOSED],
    ]);
  });

  test('the upper tail of two degrees follows the exponential inverse', () => {
    // CHIINV, ECMA-376 Part 1, 18.17.7.37. The upper tail is exp(-x/2).
    check([
      ['CHISQ.INV.RT(1E-300,2)', -2 * Math.log(1e-300), CLOSED],
      ['CHIINV(1E-300,2)', -2 * Math.log(1e-300), CLOSED],
    ]);
  });

  test('domains, refused boundaries and errors', () => {
    check([
      ['CHISQ.INV(-0.1,2)', '#NUM!'],
      ['CHISQ.INV(1.1,2)', '#NUM!'],
      ['CHISQ.INV(0.5,0)', '#NUM!'],
      ['CHISQ.INV(0.5,1E+10)', '#NUM!'],
      ['CHISQ.INV.RT(-0.1,2)', '#NUM!'],
      ['CHISQ.INV.RT(0.5,1E+10)', '#NUM!'],
      // The distribution starts at 0. The other end has no finite x and no stated error.
      ['CHISQ.INV(0,2)', '0'],
      ['CHISQ.INV(1,2)', 'function-not-calculated CHISQ.INV'],
      ['CHISQ.INV.RT(0,2)', 'function-not-calculated CHISQ.INV.RT'],
      ['CHISQ.INV.RT(Z2,2)', '0'],
      ['CHISQ.INV(0,0)', '#NUM!'],
      // 0.57*100 is 56.99999999999999, and 57 at 15 digits: no integer part is definite.
      ['CHISQ.INV(0.3,0.57*100)', 'function-not-calculated CHISQ.INV'],
      ['CHISQ.INV.RT(0.3,0.57*100)', 'function-not-calculated CHISQ.INV.RT'],
      ['CHISQ.DIST(1,0.57*100,TRUE)', 'function-not-calculated CHISQ.DIST'],
      ['CHISQ.DIST.RT(1,0.57*100)', 'function-not-calculated CHISQ.DIST.RT'],
      ['CHISQ.INV(Z4,2)', '#VALUE!'],
      ['CHISQ.INV.RT(Z5,Z4)', '#N/A'],
    ]);
  });
});

describe('extra-tests family: CHISQ.TEST', () => {
  test('CHITEST with its data', () => {
    check([
      // Statistic 1.5 with 1 degree of freedom.
      ['CHISQ.TEST({1,2},{2,1})', 0.22067136191984682, CLOSED],
      // A 2 × 2 grid has 1 degree of freedom.
      ['CHISQ.TEST({10,20;30,40},{15,15;25,45})', 0.02703007654777246, CLOSED],
      // One column of 3 has 2 degrees of freedom.
      ['CHISQ.TEST({3;7;5},{4;5;6})', 0.5442572089297024, CLOSED],
      ['CHISQ.TEST({1,2},{1,2,3})', '#N/A'],
      ['CHISQ.TEST({1,2},{0,1})', '#DIV/0!'],
      ['CHISQ.TEST({1,2},{-1,1})', 'function-not-calculated CHISQ.TEST'],
      ['CHISQ.TEST({1,2;3,4},{1,2,3,4})', 'function-not-calculated CHISQ.TEST'],
      ['CHISQ.TEST(Z5,{1})', '#N/A'],
    ]);
  });
});
