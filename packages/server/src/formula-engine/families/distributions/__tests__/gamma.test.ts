/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The gamma and chi-squared calls of the distributions family. Expected numbers are literals:
//
// - a closed form, compared within 1e-14 relative: for example CHIDIST(2,2) = e^-1 and
//   CHIINV(0.5,2) = 2 ln 2;
// - the stated formula of the subclause to 15 significant digits, compared within 1e-13 relative:
//   the text keeps 15 digits, and the kernels are within a few units of the last place here;
// - a stated example of the subclause, compared at its stated decimals. The examples of
//   18.17.7.36, 18.17.7.37, 18.17.7.131 and 18.17.7.132 that state fewer correct digits are noted
//   where they appear.
import { describe, expect, test } from 'bun:test';
import { check, run, value } from './eval';

const CLOSED = { rel: 1e-14 } as const;
const DIGITS15 = { rel: 1e-13 } as const;

describe('distributions family: GAMMALN', () => {
  test('ln Γ(x): the example, integers, a half, coercion and x <= 0', () => {
    check([
      ['GAMMALN(4.5)', 2.453736571, { abs: 5e-10 }],
      ['GAMMALN(4.5)', 2.45373657084244, DIGITS15],
      ['GAMMALN(1)', 0],
      ['GAMMALN(2)', 0],
      // ln 2! = ln 2, and ln Γ(1/2) = ln √π.
      ['GAMMALN(3)', 0.6931471805599453, CLOSED],
      ['GAMMALN(0.5)', 0.5723649429247001, CLOSED],
      ['GAMMALN(171)', 706.5730622457874, CLOSED],
      ['GAMMALN(Z2)', 0],
      ['GAMMALN(Z3)', 0],
      ['GAMMALN(Y1:Y3)', 0],
      // 18.17.7.133: x <= 0 is #NUM!.
      ['GAMMALN(0)', '#NUM!'],
      ['GAMMALN(-1)', '#NUM!'],
      ['GAMMALN(Z1)', '#NUM!'],
      ['GAMMALN(Z4)', '#VALUE!'],
      ['GAMMALN(Z5)', '#N/A'],
    ]);
  });
});

describe('distributions family: GAMMADIST and GAMMAINV', () => {
  test('GAMMADIST: cumulative and density forms, the exponential case, and the stated domain', () => {
    check([
      // The cumulative example of 18.17.7.131 states 0.068093631; the value is 0.0680936347...
      ['GAMMADIST(10,9,2,FALSE)', 0.03263902, { abs: 5e-9 }],
      ['GAMMADIST(10,9,2,FALSE)', 0.0326390196740794, DIGITS15],
      ['GAMMADIST(10,9,2,TRUE)', 0.0680936347218484, DIGITS15],
      // alpha = 1 is the exponential distribution: 1 - e^-1 and e^-1.
      ['GAMMADIST(1,1,1,TRUE)', 0.6321205588285577, CLOSED],
      ['GAMMADIST(1,1,1,FALSE)', 0.36787944117144233, CLOSED],
      ['GAMMADIST(0,1,1,TRUE)', 0],
      ['GAMMADIST(Z1,1,1,TRUE)', 0],
      ['GAMMADIST(Z3,1,1,TRUE)', 0.8646647167633873, CLOSED],
      ['GAMMADIST(1,Z3,1,TRUE)', 0.2642411176571153, CLOSED],
      ['GAMMADIST(1,1,Z3,TRUE)', 0.3934693402873666, CLOSED],
      ['GAMMADIST(Y1:Y3,1,1,TRUE)', 0.8646647167633873, CLOSED],
      ['GAMMADIST(1,1,1,Z1)', 0.36787944117144233, CLOSED],
      ['GAMMADIST(1,1,1,Z2)', 0.6321205588285577, CLOSED],
      ['GAMMADIST(1,1,1,2)', 0.6321205588285577, CLOSED],
      // The density at 0: 0 for alpha > 1, 1/beta for alpha = 1, not finite for alpha < 1.
      // At x = alpha = 10^6 the density is exp(-δ(a)) / √(2πa), with δ(a) = 1/(12a) - 1/(360a³) + ...
      ['GAMMADIST(1E+6,1E+6,1,FALSE)', 3.98942247156244e-4, { rel: 1e-12 }],
      ['GAMMADIST(0,2,1,FALSE)', 0],
      ['GAMMADIST(0,1,4,FALSE)', 0.25],
      ['GAMMADIST(0,0.5,1,FALSE)', '#NUM!'],
      // 18.17.7.131: x < 0, alpha <= 0 and beta <= 0 are #NUM!.
      ['GAMMADIST(-1,1,1,TRUE)', '#NUM!'],
      ['GAMMADIST(1,0,1,TRUE)', '#NUM!'],
      ['GAMMADIST(1,Z1,1,TRUE)', '#NUM!'],
      ['GAMMADIST(1,1,Z1,TRUE)', '#NUM!'],
      ['GAMMADIST(Z4,1,1,TRUE)', '#VALUE!'],
      ['GAMMADIST(1,1,1,Z5)', '#N/A'],
      // A text flag converts by the locale (design D3).
      ['GAMMADIST(1,1,1,Z3)', 'text-conversion'],
    ]);
  });

  test('GAMMAINV: closed forms, the example, a probability of 0 or 1, and the stated domain', () => {
    check([
      // 18.17.7.132 states 9.997130086 for GAMMAINV(0.068,9,2); the inverse of the value of
      // GAMMADIST at 0.068 is 9.9971299674...
      ['GAMMAINV(0.068,9,2)', 9.99712996747266, DIGITS15],
      ['GAMMAINV(0.5,1,1)', 0.6931471805599453, CLOSED],
      ['GAMMAINV(0.5,Z3,1)', 1.67834699001666, DIGITS15],
      ['GAMMAINV(0.5,1,Z3)', 1.3862943611198906, CLOSED],
      ['GAMMAINV(0.5,1,Y1:Y3)', 1.3862943611198906, CLOSED],
      ['GAMMAINV(0.95,0.5,1)', 1.920729410347062, { rel: 1e-12 }],
      ['GAMMAINV(Z1,1,1)', 0],
      // A probability of 1 has no finite x: #N/A (18.17.7.132).
      ['GAMMAINV(Z2,1,1)', '#N/A'],
      ['GAMMAINV(1.1,1,1)', '#NUM!'],
      ['GAMMAINV(-0.1,1,1)', '#NUM!'],
      ['GAMMAINV(0.5,0,1)', '#NUM!'],
      ['GAMMAINV(0.5,1,-1)', '#NUM!'],
      ['GAMMAINV(Z3,1,1)', '#NUM!'],
      ['GAMMAINV(Z4,1,1)', '#VALUE!'],
    ]);
  });

  test('a search and its distribution agree: GAMMADIST at GAMMAINV is the probability', () => {
    for (const p of [1e-10, 0.3, 0.5, 0.9, 1 - 1e-10]) {
      const x = Number(value(`GAMMAINV(${p},2.5,3)`));
      const back = Number(value(`GAMMADIST(${x},2.5,3,TRUE)`));
      expect(Math.abs(back - p)).toBeLessThanOrEqual(1e-13 * Math.max(p, 1 - p));
    }
  });
});

describe('distributions family: CHIDIST and CHIINV', () => {
  test('CHIDIST: examples, closed forms, truncated degrees of freedom, and the stated domain', () => {
    check([
      // 18.17.7.36 states 0.47787835 and 0.089917721; the values are 0.4778783444... and
      // 0.0899177220...
      ['CHIDIST(3.5,4)', 0.477878344488724, DIGITS15],
      ['CHIDIST(12.34,7)', 0.0899177220310847, DIGITS15],
      ['CHIDIST(2,2)', 0.36787944117144233, CLOSED],
      ['CHIDIST(Z2,2)', 0.6065306597126334, CLOSED],
      ['CHIDIST(2,Z2)', 0.157299207050285, DIGITS15],
      ['CHIDIST(2,Y1:Y3)', 0.36787944117144233, CLOSED],
      ['CHIDIST(Z1,2)', 1],
      ['CHIDIST(0,1)', 1],
      ['CHIDIST(1,1.9)', 0.317310507862914, DIGITS15],
      ['CHIDIST(1000,2)', 7.124576406741286e-218, { rel: 1e-12 }],
      // 18.17.7.36: x < 0 and degrees of freedom below 1 or above 10^10 are #NUM!.
      ['CHIDIST(-1,1)', '#NUM!'],
      ['CHIDIST(1,0)', '#NUM!'],
      ['CHIDIST(2,Z1)', '#NUM!'],
      ['CHIDIST(1,0.9)', '#NUM!'],
      ['CHIDIST(1,10000000001)', '#NUM!'],
      // 10^10 itself is in the domain of CHIDIST (> 10^10 is #NUM!), unlike CHIINV (>= 10^10).
      ['CHIDIST(1,1E+10)', 1],
      ['CHIDIST(Z4,2)', '#VALUE!'],
      ['CHIDIST(2,Z5)', '#N/A'],
    ]);
  });

  test('CHIINV: closed forms, the examples, a probability of 0 or 1, and the stated domain', () => {
    check([
      ['CHIINV(0.5,2)', 1.3862943611198906, CLOSED],
      // 18.17.7.37 states 3.356694001 and 8.38343064; the inverses are 3.3566939800... and
      // 8.3834308286...
      ['CHIINV(0.5,4)', 3.35669398003332, DIGITS15],
      ['CHIINV(0.3,7)', 8.38343082860838, DIGITS15],
      ['CHIINV(0.5,Z2)', 0.454936423119572, DIGITS15],
      ['CHIINV(0.5,Y1:Y3)', 1.3862943611198906, CLOSED],
      ['CHIINV(1E-12,2)', 55.262042231857095, { rel: 1e-12 }],
      ['CHIINV(Z2,2)', 0],
      ['CHIINV(0,2)', '#N/A'],
      ['CHIINV(Z1,2)', '#N/A'],
      ['CHIINV(1.1,2)', '#NUM!'],
      ['CHIINV(-0.1,2)', '#NUM!'],
      ['CHIINV(0.5,Z1)', '#NUM!'],
      ['CHIINV(0.5,10000000000)', '#NUM!'],
      ['CHIINV(Z3,2)', '#NUM!'],
      ['CHIINV(Z4,2)', '#VALUE!'],
    ]);
  });

  test('CHIDIST at CHIINV is the probability', () => {
    for (const p of [1e-12, 0.3, 0.5, 0.99]) {
      const x = Number(value(`CHIINV(${p},3)`));
      const back = Number(value(`CHIDIST(${x},3)`));
      expect(Math.abs(back - p)).toBeLessThanOrEqual(1e-13 * Math.max(p, 1 - p));
    }
    expect(run('CHIINV(0.3,3)').value).toBe(run('CHIINV(0.3,3.9)').value);
  });
});
