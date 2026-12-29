/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The beta, F and Student t calls of the distributions family. Expected numbers are literals: a
// closed form within 1e-14 relative, a value whose text has 15 significant digits within 1e-13
// relative, or a stated example of the subclause at its stated decimals. The examples of
// 18.17.7.28, 18.17.7.321 and 18.17.7.325 that state fewer correct digits are noted where they
// appear.
import { describe, expect, test } from 'bun:test';
import { check, value } from './eval';

const CLOSED = { rel: 1e-14 } as const;
const DIGITS15 = { rel: 1e-13 } as const;

describe('distributions family: BETADIST and BETAINV', () => {
  test('BETADIST: examples, bounds, optional and empty bounds, and the stated domain', () => {
    check([
      ['BETADIST(0.5,1,2)', 0.75, CLOSED],
      ['BETADIST(0.5,1,2,-4.5,7.3)', 0.66791152, { abs: 5e-9 }],
      ['BETADIST(0.5,1,2,-4.5,7.3)', 0.667911519678253, DIGITS15],
      ['BETADIST(0.5,1,2,,2.3)', 0.387523629, { abs: 5e-10 }],
      // I_0.5(2,3) = 11/16 and I_0.25(2,3) = 67/256.
      ['BETADIST(0.5,2,3,0,1)', 0.6875, CLOSED],
      ['BETADIST(0.5,2,3)', 0.6875, CLOSED],
      ['BETADIST(0.5,2,3,)', 0.6875, CLOSED],
      ['BETADIST(0.5,2,3,0)', 0.6875, CLOSED],
      ['BETADIST(0.5,2,3,0,Z3)', 0.26171875, CLOSED],
      ['BETADIST(0.5,2,3,0,Y1:Y3)', 0.26171875, CLOSED],
      ['BETADIST(0.5,Z2,3,0,1)', 0.875, CLOSED],
      ['BETADIST(0.5,2,Z2,0,1)', 0.25, CLOSED],
      ['BETADIST(0.5,2,Z3,0,1)', 0.5, CLOSED],
      ['BETADIST(0.5,2,3,Z1,1)', 0.6875, CLOSED],
      ['BETADIST(Z1,2,3,0,1)', 0],
      ['BETADIST(Z2,2,3,0,1)', 1],
      ['BETADIST(2,1,1,1,3)', 0.5, CLOSED],
      ['BETADIST(0,2,3)', 0],
      ['BETADIST(1,2,3)', 1],
      // 18.17.7.27: alpha or beta <= 0, x < A, x > B and A = B are #NUM!.
      ['BETADIST(0.5,0,3)', '#NUM!'],
      ['BETADIST(0.5,Z1,3,0,1)', '#NUM!'],
      ['BETADIST(0.5,2,Z1,0,1)', '#NUM!'],
      ['BETADIST(-0.1,2,3)', '#NUM!'],
      ['BETADIST(Z3,2,3,0,1)', '#NUM!'],
      ['BETADIST(Y1:Y3,2,3,0,1)', '#NUM!'],
      ['BETADIST(0.5,2,3,Z2,1)', '#NUM!'],
      ['BETADIST(0.5,2,3,Z3,1)', '#NUM!'],
      ['BETADIST(0.5,2,3,0,Z1)', '#NUM!'],
      ['BETADIST(Z4,2,3,0,1)', '#VALUE!'],
      ['BETADIST(0.5,2,3,0,Z5)', '#N/A'],
      // An empty B has two readings and no evidence: refused.
      ['BETADIST(0.5,2,3,0,)', 'function-not-calculated BETADIST'],
    ]);
  });

  test('BETAINV: closed forms, examples, bounds, and the stated domain', () => {
    check([
      // 18.17.7.28 states 0.29289341, -1.043857765 and 0.673654842: the inverse of 1 - (1 - x)²
      // at 0.5 is 1 - √0.5 = 0.2928932188...
      ['BETAINV(0.5,1,2)', 0.2928932188134524, CLOSED],
      ['BETAINV(0.5,1,2,-4.5,7.3)', -1.04386001800126, DIGITS15],
      ['BETAINV(0.5,1,2,,2.3)', 0.673654403270941, DIGITS15],
      ['BETAINV(0.5,2,3,0,1)', 0.38572756813239, DIGITS15],
      ['BETAINV(0.5,2,3)', 0.38572756813239, DIGITS15],
      ['BETAINV(0.5,2,3,)', 0.38572756813239, DIGITS15],
      ['BETAINV(0.5,2,3,0,Z3)', 0.771455136264779, DIGITS15],
      ['BETAINV(0.5,1,1)', 0.5, CLOSED],
      ['BETAINV(0.25,1,1,1,3)', 1.5, CLOSED],
      // I_x(1,3) = 1 - (1 - x)³ and I_x(2,1) = x².
      ['BETAINV(0.5,Z2,3,0,1)', 0.2062994740159002, CLOSED],
      ['BETAINV(0.5,2,Z2,0,1)', 0.7071067811865476, CLOSED],
      ['BETAINV(0.5,2,Z3,0,1)', 0.5, CLOSED],
      ['BETAINV(0.999,2,Z2)', 0.9994998749374609, CLOSED],
      // 18.17.7.28: alpha or beta <= 0, a probability <= 0 or >= 1, and A >= B are #NUM!.
      ['BETAINV(0,2,3)', '#NUM!'],
      ['BETAINV(Z1,2,3,0,1)', '#NUM!'],
      ['BETAINV(Z2,2,3,0,1)', '#NUM!'],
      ['BETAINV(1.1,2,3)', '#NUM!'],
      ['BETAINV(0.5,0,3)', '#NUM!'],
      ['BETAINV(0.5,2,3,1,1)', '#NUM!'],
      ['BETAINV(0.5,2,3,Z3,1)', '#NUM!'],
      ['BETAINV(Z4,2,3,0,1)', '#VALUE!'],
      ['BETAINV(0.5,2,3,0,)', 'function-not-calculated BETAINV'],
    ]);
  });

  test('BETADIST at BETAINV is the probability', () => {
    for (const p of [1e-12, 0.3, 0.5, 0.8, 1 - 1e-12]) {
      const x = Number(value(`BETAINV(${p},2,3)`));
      const back = Number(value(`BETADIST(${x},2,3)`));
      expect(Math.abs(back - p)).toBeLessThanOrEqual(1e-13 * Math.max(p, 1 - p));
    }
  });
});

describe('distributions family: FDIST and FINV', () => {
  test('FDIST: the example, closed forms, truncated degrees of freedom, and the stated domain', () => {
    check([
      ['FDIST(12.345,3,4)', 0.017226183, { abs: 5e-10 }],
      ['FDIST(12.345,3,4)', 0.0172261831604435, DIGITS15],
      // F(2,2): P(F > x) = 1/(1 + x). F(1,2): 1 - √(x/(x+2)). F(2,1): √(1/(1+2x)).
      ['FDIST(1,2,2)', 0.5, CLOSED],
      ['FDIST(3,2,2)', 0.25, CLOSED],
      ['FDIST(Z3,2,2)', 0.3333333333333333, CLOSED],
      ['FDIST(1,Z2,2)', 0.42264973081037427, CLOSED],
      ['FDIST(1,2,Z2)', 0.5773502691896258, CLOSED],
      ['FDIST(1,Z3,2)', 0.5, CLOSED],
      ['FDIST(1,2,Y1:Y3)', 0.5, CLOSED],
      ['FDIST(1,2.9,2.9)', 0.5, CLOSED],
      ['FDIST(Z1,2,2)', 1],
      ['FDIST(1E+300,2,2)', 1e-300, { rel: 1e-12 }],
      ['FDIST(1E+308,2,1)', 7.071067811865475e-155, { rel: 1e-12 }],
      // FDIST(x, 2, 1) = √w with w = 1 / (1 + 2x): √5 · 10^-153 at 10^305.
      ['FDIST(1E+305,2,1)', 2.2360679774997897e-153, { rel: 1e-12 }],
      // 18.17.7.118: a negative x, and degrees of freedom below 1 or 10^10 and above, are #NUM!.
      ['FDIST(-1,2,2)', '#NUM!'],
      ['FDIST(1,0,2)', '#NUM!'],
      ['FDIST(1,2,Z1)', '#NUM!'],
      ['FDIST(1,10000000000,2)', '#NUM!'],
      ['FDIST(Z4,2,2)', '#VALUE!'],
      ['FDIST(1,2,Z5)', '#N/A'],
    ]);
  });

  test('FINV: closed forms, the example, a probability of 0 or 1, and the stated domain', () => {
    check([
      ['FINV(0.5,3,4)', 0.940534076, { abs: 5e-10 }],
      ['FINV(0.5,3,4)', 0.940534076367756, DIGITS15],
      ['FINV(0.5,2,2)', 1, CLOSED],
      ['FINV(0.25,2,2)', 3, CLOSED],
      ['FINV(0.5,Z2,2)', 0.6666666666666666, CLOSED],
      ['FINV(0.5,2,Z2)', 1.5, CLOSED],
      ['FINV(0.5,Z3,2)', 1, CLOSED],
      ['FINV(1E-12,2,2)', 999999999999, { rel: 1e-12 }],
      ['FINV(0.999999,2,2)', 0.000001000001000001, { rel: 1e-9 }],
      ['FINV(Z2,2,2)', 0],
      // A probability of 0 has no finite x: #N/A (18.17.7.121).
      ['FINV(0,2,2)', '#N/A'],
      ['FINV(Z1,2,2)', '#N/A'],
      ['FINV(1.1,2,2)', '#NUM!'],
      ['FINV(Z3,2,2)', '#NUM!'],
      ['FINV(0.5,0,2)', '#NUM!'],
      ['FINV(0.5,2,10000000000)', '#NUM!'],
      ['FINV(Z4,2,2)', '#VALUE!'],
    ]);
  });
});

describe('distributions family: TDIST and TINV', () => {
  test('TDIST: closed forms, the examples, tails, truncation, and the stated domain', () => {
    check([
      // 18.17.7.321 states 0.027322464 and 0.054644927; the values are 0.02732246498... and
      // 0.05464492997...
      ['TDIST(1.959999998,60,1)', 0.0273224649879605, DIGITS15],
      ['TDIST(1.959999998,60,2)', 0.0546449299759211, DIGITS15],
      // One degree of freedom is the Cauchy distribution: P(T > x) = 1/2 - atan(x)/π. Two degrees
      // of freedom: P(T > x) = (1 - x/√(x² + 2)) / 2.
      ['TDIST(1,1,1)', 0.25, CLOSED],
      ['TDIST(Z3,1,1)', 0.14758361765043326, CLOSED],
      ['TDIST(Y1:Y3,1,1)', 0.14758361765043326, CLOSED],
      ['TDIST(1,Z3,1)', 0.21132486540518713, CLOSED],
      ['TDIST(1,2.9,1)', 0.21132486540518713, CLOSED],
      ['TDIST(1,1,Z3)', 0.5, CLOSED],
      ['TDIST(1,1,2.9)', 0.5, CLOSED],
      ['TDIST(0,1,2)', 1],
      ['TDIST(Z1,1,1)', 0.5],
      ['TDIST(1E+200,1,2)', 6.366197723675814e-201, { rel: 1e-12 }],
      // 18.17.7.321: degrees of freedom below 1, tails other than 1 or 2, and x < 0 are #NUM!.
      ['TDIST(1,1,3)', '#NUM!'],
      ['TDIST(1,1,Z1)', '#NUM!'],
      ['TDIST(-1,1,1)', '#NUM!'],
      ['TDIST(1,0,1)', '#NUM!'],
      ['TDIST(1,Z1,1)', '#NUM!'],
      ['TDIST(Z4,1,1)', '#VALUE!'],
      ['TDIST(1,1,Z5)', '#N/A'],
    ]);
  });

  test('TINV: closed forms, the example, a probability of 0 or 1, and the stated domain', () => {
    check([
      ['TINV(0.5,1)', 1, CLOSED],
      ['TINV(0.5,Z2)', 1, CLOSED],
      ['TINV(0.5,Z3)', 0.816496580927726, CLOSED],
      ['TINV(0.5,Y1:Y3)', 0.816496580927726, CLOSED],
      // 18.17.7.325 states 1.95999999; the inverse of 0.054644927 at 60 degrees is 1.9600000228...
      ['TINV(0.054644927,60)', 1.96000002286236, DIGITS15],
      // Cauchy: the two-tailed x at p is tan(π (1 - p) / 2).
      ['TINV(1E-10,1)', 6366197723.675814, { rel: 1e-12 }],
      ['TINV(0.9999999,1)', 1.5707963267948978e-7, { rel: 1e-9 }],
      ['TINV(Z2,1)', 0],
      ['TINV(0,1)', '#N/A'],
      ['TINV(Z1,1)', '#N/A'],
      ['TINV(1.1,1)', '#NUM!'],
      ['TINV(Z3,1)', '#NUM!'],
      ['TINV(0.5,0)', '#NUM!'],
      ['TINV(0.5,Z1)', '#NUM!'],
      ['TINV(Z4,1)', '#VALUE!'],
    ]);
  });

  test('TDIST at TINV is the probability', () => {
    for (const p of [1e-10, 0.1, 0.5, 0.99]) {
      const x = Number(value(`TINV(${p},5)`));
      const back = Number(value(`TDIST(${x},5,2)`));
      expect(Math.abs(back - p)).toBeLessThanOrEqual(1e-13 * Math.max(p, 1 - p));
    }
  });
});
