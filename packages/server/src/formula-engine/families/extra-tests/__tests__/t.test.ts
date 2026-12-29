/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The Student t calls of the extra-tests family. Each expected number comes from a closed form of
// the t distribution that is independent of the code under test:
//
// - 1 degree of freedom: F(x) = 1/2 + atan(x)/π, f(x) = 1/(π(1 + x²)), x(p) = tan(π(p - 1/2)).
// - 2 degrees of freedom: F(x) = 1/2 + x/(2√(2 + x²)), f(x) = (2 + x²)^(-3/2), and the
//   two-tailed x(p) = √(2q²/(1 - q²)) with q = 1 - p.
// - 3 degrees of freedom: F(x) = 1/2 + (atan(u) + u/(1 + u²))/π with u = x/√3, and
//   f(x) = 6√3/(π(3 + x²)²).
import { describe, test } from 'bun:test';
import { check, type Rule } from './eval';

/** A value from a closed form, within 1E-13 of it. */
const CLOSED: Rule = { rel: 1e-13 };

describe('extra-tests family: T.DIST', () => {
  test('the cumulative distribution at any real x', () => {
    check([
      ['T.DIST(0.3,1,TRUE)', 0.5927735790777423, CLOSED],
      ['T.DIST(-3,1,TRUE)', 0.10241638234956672, CLOSED],
      // Past 1E+150 the kernel keeps ln w: the left tail is atan(1/|x|)/π.
      ['T.DIST(-1E+200,1,TRUE)', 3.1830988618379067e-201, CLOSED],
      ['T.DIST(1E+200,1,TRUE)', 1, CLOSED],
      // The left tail of 2 degrees of freedom at -1E+5 is 1/(s(s + 1E+5)), s = √(2 + 1E+10).
      ['T.DIST(-1E+5,2,TRUE)', 4.999999999249999e-11, CLOSED],
      ['T.DIST(1.5,2,TRUE)', 0.8638034375544994, CLOSED],
      ['T.DIST(2,3,TRUE)', 0.9303370157205784, CLOSED],
      ['T.DIST(0,7,TRUE)', 0.5, CLOSED],
      // degrees-freedom is truncated: 2.9 is 2.
      ['T.DIST(1.5,2.9,TRUE)', 0.8638034375544994, CLOSED],
    ]);
  });

  test('the density', () => {
    check([
      ['T.DIST(2,1,FALSE)', 0.06366197723675814, CLOSED],
      ['T.DIST(-2,1,FALSE)', 0.06366197723675814, CLOSED],
      ['T.DIST(0.5,2,FALSE)', 0.2962962962962963, CLOSED],
      ['T.DIST(1,3,FALSE)', 0.20674833578317203, CLOSED],
      ['T.DIST(1E+200,1,FALSE)', '0'],
      // A number flag reads as a logical value: 0 is FALSE, and 5 is TRUE.
      ['T.DIST(2,1,0)', 0.06366197723675814, CLOSED],
      ['T.DIST(0.3,1,5)', 0.5927735790777423, CLOSED],
    ]);
  });

  test('errors and argument reads', () => {
    check([
      ['T.DIST(1,0.9,TRUE)', '#NUM!'],
      ['T.DIST(1,-1,FALSE)', '#NUM!'],
      ['T.DIST(Z4,1,TRUE)', '#VALUE!'],
      ['T.DIST(1,Z5,TRUE)', '#N/A'],
      // The leftmost error wins, before any conversion.
      ['T.DIST(Z4,Z5,TRUE)', '#N/A'],
      ['T.DIST(Z5,1,1/0)', '#N/A'],
      // An error flag stops the call before a text converts.
      ['T.DIST(Z4,1,Z5)', '#N/A'],
      // A text flag depends on the locale.
      ['T.DIST(1,1,Z3)', 'text-conversion'],
      // A logical value is 1, an empty cell 0, and a text number converts.
      ['T.DIST(Z2,1,TRUE)', 0.75, CLOSED],
      ['T.DIST(Z1,1,TRUE)', 0.5, CLOSED],
      // Z3 is the text "2": 2 degrees of freedom.
      ['T.DIST(0.3,Z3,TRUE)', 0.6037571695799112, CLOSED],
    ]);
  });
});

describe('extra-tests family: T.DIST.RT and T.DIST.2T', () => {
  test('the right tail at any real x', () => {
    check([
      ['T.DIST.RT(1E+10,1)', 3.183098861837907e-11, CLOSED],
      ['T.DIST.RT(-2,2)', 0.9082482904638631, CLOSED],
      ['T.DIST.RT(0.7,3)', 0.2671634991523818, CLOSED],
      ['T.DIST.RT(-1E+200,1)', 1, CLOSED],
      ['T.DIST.RT(0,4)', 0.5, CLOSED],
      ['T.DIST.RT(1,0)', '#NUM!'],
      ['T.DIST.RT(Z4,1)', '#VALUE!'],
    ]);
  });

  test('two tails, as TDIST with two tails', () => {
    check([
      ['T.DIST.2T(2,3)', 0.13932596855884305, CLOSED],
      ['T.DIST.2T(1E+10,1)', 2 * 3.183098861837907e-11, CLOSED],
      ['T.DIST.2T(0,5)', 1, CLOSED],
      ['T.DIST.2T(-1,2)', '#NUM!'],
      ['T.DIST.2T(1,0.5)', '#NUM!'],
      ['T.DIST.2T(Z5,Z4)', '#N/A'],
      ['T.DIST.2T(1,Z4)', '#VALUE!'],
    ]);
  });
});

describe('extra-tests family: T.INV and T.INV.2T', () => {
  test('the left-tail inverse, with the sign of p - 1/2', () => {
    check([
      ['T.INV(0.9,1)', 3.077683537175253, CLOSED],
      ['T.INV(0.1,1)', -3.077683537175253, CLOSED],
      ['T.INV(1E-10,1)', -3183098861.8379064, CLOSED],
      // 1 - 0.999 is exact, so the two-tailed probability is 2(1 - 0.999).
      ['T.INV(0.999,2)', 22.327124770119866, CLOSED],
      ['T.INV(0.5,9)', '0'],
    ]);
  });

  test('the two-tailed inverse', () => {
    check([
      ['T.INV.2T(0.05,2)', 4.302652729749462, CLOSED],
      ['T.INV.2T(1E-8,2)', 9999.999924999998, CLOSED],
      ['T.INV.2T(0.5,1)', 1, CLOSED],
    ]);
  });

  test('domains, refused boundaries and errors', () => {
    check([
      ['T.INV(-0.1,2)', '#NUM!'],
      ['T.INV(1.1,2)', '#NUM!'],
      ['T.INV(0.5,0)', '#NUM!'],
      ['T.INV.2T(-0.1,2)', '#NUM!'],
      ['T.INV.2T(0.3,0.5)', '#NUM!'],
      // P(|X| > 0) is 1. The other ends have no finite x and no stated error.
      ['T.INV(0,2)', 'function-not-calculated T.INV'],
      ['T.INV(1,2)', 'function-not-calculated T.INV'],
      ['T.INV(Z1,2)', 'function-not-calculated T.INV'],
      ['T.INV.2T(0,2)', 'function-not-calculated T.INV.2T'],
      ['T.INV.2T(Z2,2)', '0'],
      ['T.INV.2T(1,0)', '#NUM!'],
      // 0.57*100 is 56.99999999999999, and 57 at 15 digits: no integer part is definite.
      ['T.INV(0.3,0.57*100)', 'function-not-calculated T.INV'],
      ['T.INV.2T(0.3,0.57*100)', 'function-not-calculated T.INV.2T'],
      ['T.DIST(1,0.57*100,TRUE)', 'function-not-calculated T.DIST'],
      ['T.DIST.2T(1,0.57*100)', 'function-not-calculated T.DIST.2T'],
      ['T.DIST.RT(1,0.57*100)', 'function-not-calculated T.DIST.RT'],
      // A domain error wins over a refused boundary.
      ['T.INV(0,0)', '#NUM!'],
      ['T.INV(Z4,2)', '#VALUE!'],
      ['T.INV.2T(Z5,2)', '#N/A'],
    ]);
  });
});

describe('extra-tests family: T.TEST', () => {
  test('TTEST with its data, tails and types', () => {
    check([
      // Paired: differences -1, 0, -2, so t = √3 with 2 degrees of freedom.
      ['T.TEST({1,2,3},{2,2,5},2,1)', 0.2254033307585167, CLOSED],
      // Pooled: means 2 and 4, pooled variance 5, so t = 2/√5 with 2 degrees of freedom.
      ['T.TEST({1,3},{2,6},1,2)', 0.2327387580875756, CLOSED],
      ['T.TEST({1,3},{2,6},2,2)', 2 * 0.2327387580875756, CLOSED],
      ['T.TEST({1,3},{2,6},3,2)', '#NUM!'],
      ['T.TEST({1,3},{2,6},2,4)', '#NUM!'],
      // Unequal variances give t² = 4/5 and 25/17 degrees of freedom.
      ['T.TEST({1,3},{2,6},2,3)', 0.49313270812084714, CLOSED],
      ['T.TEST({1,2},{1,2,3},2,1)', 'function-not-calculated T.TEST'],
      ['T.TEST({1,#N/A},{1,2},2,2)', '#N/A'],
      ['T.TEST({1,1},{1,1},2,2)', '#DIV/0!'],
    ]);
  });
});
