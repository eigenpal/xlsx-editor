/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// F.DIST, F.DIST.RT, F.INV, F.INV.RT and F.TEST with the signatures of `profile.ts`.
//
// The expected values come from closed forms of the F distribution, never from the code under
// test: for m = n = 2 the lower tail is x / (1 + x); for m = 2 the upper tail is
// (1 + 2x/n)^(-n/2); for m = n = 1 the lower tail is (2/π) atan(√x); for n = 2 the lower tail is
// (mx / (2 + mx))^(m/2); for m = n = 4 the lower tail is z²(3 - 2z) with z = x / (1 + x); and for
// m = n the median is 1. The examples of FDIST, FINV and FTEST (ECMA-376 Part 1, 18.17.7.118,
// 18.17.7.121, 18.17.7.128) give the mirrored names their values, to the 9 digits they show.
import { describe, expect, test } from 'bun:test';
import { profileOf, SIGNATURES } from '../index';
import { ALL, check, evaluate, value } from './extra-f-eval';

/** The bound of a value that an example shows to 9 decimal places. */
const SHOWN = { abs: 5e-10 } as const;
const R = (rel: number) => ({ rel }) as const;

describe('extra F family: closed forms', () => {
  test('m = n = 2: x / (1 + x), its complement, its density and inverses', () => {
    check([
      ['F.DIST(3,2,2,TRUE)', 0.75, R(1e-14)],
      ['F.DIST.RT(3,2,2)', 0.25, R(1e-14)],
      ['F.DIST(3,2,2,FALSE)', 0.0625, R(1e-14)],
      ['F.INV(0.75,2,2)', 3, R(1e-12)],
      ['F.INV.RT(0.25,2,2)', 3, R(1e-12)],
      // The degrees of freedom are truncated.
      ['F.DIST.RT(3,2.9,2.1)', 0.25, R(1e-14)],
    ]);
  });

  test('m = 2 and n = 5, m = n = 1, m = 3 and n = 2, m = n = 4', () => {
    check([
      ['F.DIST.RT(1.5,2,5)', 0.3088161777508183, R(1e-13)],
      ['F.DIST(1.5,2,5,FALSE)', 0.19301011109426144, R(1e-13)],
      ['F.INV(0.3,2,5)', 0.38337276945463283, R(1e-11)],
      ['F.DIST(3,1,1,TRUE)', 2 / 3, R(1e-14)],
      ['F.DIST.RT(3,1,1)', 1 / 3, R(1e-14)],
      ['F.DIST(3,1,1,FALSE)', 0.04594407461848267, R(1e-13)],
      ['F.DIST(1,3,2,TRUE)', 0.46475800154489005, R(1e-13)],
      ['F.DIST(1,3,2,FALSE)', 0.27885480092693404, R(1e-13)],
      ['F.DIST(1,4,4,FALSE)', 0.375, R(1e-14)],
      ['F.DIST(0.25,4,4,TRUE)', 0.104, R(1e-13)],
      ['F.INV(0.104,4,4)', 0.25, R(1e-11)],
    ]);
  });

  test('even degrees of freedom: exact binomial sums', () => {
    // For integer a and b, I_x(a, b) = Σ_{j=a}^{a+b-1} C(a+b-1, j) x^j (1-x)^(a+b-1-j): the
    // expected values are these sums in exact rational arithmetic, rounded once to a double, and
    // the inverses bisect the exact lower tail to 80 halvings.
    check([
      ['F.DIST.RT(2.5,6,10)', 0.096256, R(1e-12)],
      ['F.DIST(2.5,6,10,TRUE)', 0.903744, R(1e-13)],
      ['F.DIST.RT(1.3,40,60)', 0.17612616011073556, R(1e-11)],
      ['F.DIST(1.3,40,60,TRUE)', 0.8238738398892644, R(1e-12)],
      ['F.DIST(0.05,8,4,TRUE)', 0.00031666987476016914, R(1e-11)],
      ['F.DIST.RT(30,4,2)', 0.03251814028486966, R(1e-12)],
      ['F.DIST(0.7,100,100,TRUE)', 0.038010709372756316, R(1e-10)],
      ['F.INV(0.95,6,10)', 3.2171745473989932, R(1e-10)],
      ['F.INV(0.01,40,60)', 0.49519384118921017, R(1e-10)],
      ['F.INV.RT(0.05,8,4)', 6.041044476119156, R(1e-10)],
    ]);
  });

  test('the median of m = n is 1, also for large degrees of freedom', () => {
    check([
      ['F.DIST.RT(1,7,7)', 0.5, R(1e-14)],
      ['F.DIST(1,1000000,1000000,TRUE)', 0.5, R(1e-9)],
      ['F.INV(0.5,7,7)', 1, R(1e-12)],
      ['F.INV.RT(0.5,1000,1000)', 1, R(1e-10)],
    ]);
  });

  test('the examples of FDIST, FINV and FTEST, under their extension names', () => {
    check([
      ['F.DIST.RT(12.345,3,4)', 0.017226183, SHOWN],
      ['F.DIST(12.345,3,4,TRUE)', 0.982773817, SHOWN],
      ['F.INV.RT(0.5,3,4)', 0.940534076, SHOWN],
      ['F.INV(0.5,3,4)', 0.940534076, SHOWN],
      ['F.TEST(D6:D10,E6:E10)', 0.648317847, SHOWN],
    ]);
  });

  test('a quantile below the least double is 0, the nearest number (18.17.5.4)', () => {
    // I_z(1/2, 5/2) is proportional to √z for a small z, so x is near 1E-400.
    expect(evaluate('F.INV(1E-200,1,5)').value).toBe('0');
  });

  test('tails keep their precision at the ends', () => {
    check([
      // (2/π) atan(1/√x) for m = n = 1.
      ['F.DIST.RT(1E+300,1,1)', 6.366197723675813e-151, R(1e-12)],
      // p / (1 - p) and (1 - p) / p for m = n = 2.
      ['F.INV(1E-10,2,2)', 1.0000000001e-10, R(1e-11)],
      ['F.INV.RT(1E-10,2,2)', 9999999999, R(1e-11)],
      // A ratio past the double range: the upper tail is (1 + 2x/n)^(-n/2) for m = 2.
      ['F.DIST.RT(1E+308,2,1)', 0, { abs: 1e-150 }],
      ['F.DIST(1E+308,2,1,TRUE)', 1, R(1e-15)],
    ]);
  });

  test('the density at 0, and the reciprocal relation of the tails', () => {
    check([
      ['F.DIST(0,2,5,FALSE)', 1, 'exact'],
      ['F.DIST(0,3,5,FALSE)', 0, 'exact'],
      ['F.DIST(0,1,5,TRUE)', 0, 'exact'],
      ['F.DIST.RT(0,1,5)', 1, 'exact'],
    ]);
    // P(F(m, n) <= x) = P(F(n, m) >= 1/x).
    for (const [x, m, n] of [
      [0.37, 5, 7],
      [2.5, 3, 11],
      [9, 12, 2],
    ] as const) {
      const lower = Number(value(`F.DIST(${x},${m},${n},TRUE)`));
      const upper = Number(value(`F.DIST.RT(${1 / x},${n},${m})`));
      expect(Math.abs(lower - upper)).toBeLessThanOrEqual(1e-14);
      // F.INV and F.INV.RT invert each tail.
      expect(Number(value(`F.INV(${lower},${m},${n})`))).toBeCloseTo(x, 10);
      expect(Number(value(`F.INV.RT(${1 - lower},${m},${n})`))).toBeCloseTo(x, 10);
    }
  });

  test('F.TEST: closed forms, skipped values, and the cap of 1', () => {
    check([
      // Variances 2.5 and 10, m = n = 4, f = 1/4: 2 I_0.2(2, 2) = 2 · 0.104.
      ['F.TEST({1,2,3,4,5},{2,4,6,8,10})', 0.208, R(1e-13)],
      ['F.TEST({2,4,6,8,10},{1,2,3,4,5})', 0.208, R(1e-13)],
      // Equal variances: twice a tail of 1/2.
      ['F.TEST({1,2,3},{4,5,6})', 1, R(1e-14)],
      // B1:B6 gives 1, 2 and 3: the text, the logical value and the empty cell are skipped.
      ['F.TEST(B1:B6,{4,5,6})', 1, R(1e-14)],
    ]);
  });
});

describe('extra F family: errors and coercion', () => {
  test('the domain of FDIST and FINV', () => {
    check([
      ['F.DIST(-1,2,2,TRUE)', '#NUM!'],
      ['F.DIST.RT(-1E-300,2,2)', '#NUM!'],
      ['F.DIST.RT(1,0.9,2)', '#NUM!'],
      ['F.DIST.RT(1,2,10000000000)', '#NUM!'],
      // n = 2: 1 - (mx / (2 + mx))^(m/2), near 1 - 1/e for a large m.
      ['F.DIST.RT(1,9999999999.9,2)', 0.6321205588285577, R(1e-6)],
      ['F.INV(-0.1,2,2)', '#NUM!'],
      ['F.INV.RT(1.1,2,2)', '#NUM!'],
      ['F.INV(0.5,2,0)', '#NUM!'],
      ['F.INV(0,2,2)', 0, 'exact'],
      ['F.INV(1,2,2)', '#N/A'],
      ['F.INV.RT(1,2,2)', 0, 'exact'],
      ['F.INV.RT(0,2,2)', '#N/A'],
    ]);
  });

  test('errors, text and logical values in the arguments', () => {
    check([
      ['F.DIST.RT(Z5,2,2)', '#N/A'],
      ['F.DIST.RT(2,Z5,1/0)', '#N/A'],
      ['F.DIST.RT(Z4,2,2)', '#VALUE!'],
      // The text "2" is 2, TRUE is 1.
      ['F.DIST.RT(Z3,2,2)', 1 / 3, R(1e-14)],
      ['F.DIST.RT(Z2,2,2)', 0.5, R(1e-14)],
      ['F.DIST(3,2,2,1)', 0.75, R(1e-14)],
      ['F.DIST(3,2,2,0)', 0.0625, R(1e-14)],
      ['F.DIST(3,2,2,Z5)', '#N/A'],
      ['F.TEST({1,2},Z5)', '#N/A'],
      ['F.TEST({1,#DIV/0!},{1,2})', '#DIV/0!'],
    ]);
  });

  test('an unsupported argument wins over an error argument', () => {
    expect(value('F.DIST.RT(Z5,F1,2)')).toBe('input-not-calculated F1');
    expect(value('F.DIST(1,2,2,F1)')).toBe('input-not-calculated F1');
    // F.TEST reads its arrays in argument order, as FTEST does: the first stop wins.
    expect(value('F.TEST(F1,Z5)')).toBe('input-not-calculated F1');
    expect(value('F.TEST(Z5,F1)')).toBe('#N/A');
  });

  test('argument counts outside an entry are not calculated', () => {
    expect(value('F.DIST(1,2,2)')).toBe('function-not-calculated F.DIST');
    expect(value('F.DIST.RT(1,2)')).toBe('function-not-calculated F.DIST.RT');
    expect(value('F.INV(0.5,2,2,1)')).toBe('function-not-calculated F.INV');
    expect(value('F.TEST({1,2})')).toBe('function-not-calculated F.TEST');
  });
});

describe('extra F family: open calls', () => {
  test('each gap refuses with the function name, after the gap reaches onOpen', () => {
    for (const [call, name, gap] of [
      ['F.DIST(0,1,5,FALSE)', 'F.DIST', 'pole'],
      ['F.DIST(2,0.57*100,5,TRUE)', 'F.DIST', 'count'],
      ['F.DIST.RT(2,5,0.57*100)', 'F.DIST.RT', 'count'],
      ['F.INV(0.5,0.57*100,5)', 'F.INV', 'count'],
      ['F.INV.RT(0.5,5,0.57*100)', 'F.INV.RT', 'count'],
      ['F.TEST({1},{1,2})', 'F.TEST', 'unspecified'],
      ['F.TEST({3,3,3},{1,2})', 'F.TEST', 'unspecified'],
      ['F.TEST(1,{1,2})', 'F.TEST', 'unspecified'],
      ['F.TEST((Y1:Y2,Y3),{1,2})', 'F.TEST', 'unspecified'],
    ] as const) {
      const r = evaluate(call);
      expect([call, r.value, r.gaps]).toEqual([
        call,
        `function-not-calculated ${name}`,
        [[name, gap]],
      ]);
    }
  });
});

describe('extra F family: profile and saved names', () => {
  test('without a profile, each entry refuses before it reads an argument', () => {
    for (const call of [
      'F.DIST(F1,2,2,TRUE)',
      'F.DIST.RT(F1,2,2)',
      'F.INV(F1,2,2)',
      'F.INV.RT(F1,2,2)',
      'F.TEST(F1,{1,2})',
    ]) {
      const name = call.slice(0, call.indexOf('('));
      // The call counts its own step, and reads no argument: F1 would give input-not-calculated.
      const r = evaluate(call, {});
      expect([r.value, r.steps]).toEqual([`function-not-calculated ${name}`, 1]);
    }
  });

  test('a profile with another signature text, or another name, does not calculate', () => {
    const changed = { accepted: new Map([['F.DIST.RT', `${SIGNATURES['F.DIST.RT']} `]]) };
    expect(value('F.DIST.RT(3,2,2)', { profile: changed })).toBe(
      'function-not-calculated F.DIST.RT'
    );
    const other = profileOf(['F.DIST']);
    expect(value('F.DIST.RT(3,2,2)', { profile: other })).toBe('function-not-calculated F.DIST.RT');
    expect(Number(value('F.DIST(3,2,2,TRUE)', { profile: other }))).toBeCloseTo(0.75, 14);
  });

  test('the saved prefix names the same entry', () => {
    check([
      ['_xlfn.F.DIST(3,2,2,TRUE)', 0.75, R(1e-14)],
      ['_xlfn.F.DIST.RT(3,2,2)', 0.25, R(1e-14)],
      ['_xlfn.F.INV(0.75,2,2)', 3, R(1e-12)],
      ['_xlfn.F.INV.RT(0.25,2,2)', 3, R(1e-12)],
      ['_xlfn.F.TEST({1,2,3},{4,5,6})', 1, R(1e-14)],
    ]);
  });
});

describe('extra F family: work bounds and fault controls', () => {
  test('each call counts its kernel steps, and the run cap stops it', () => {
    const full = evaluate('F.INV(0.3,7,9)').steps;
    expect(full).toBeGreaterThan(10);
    expect(full).toBeLessThan(20_000);
    expect(value('F.INV(0.3,7,9)', { profile: ALL, limits: { maxRunSteps: full - 1 } })).toBe(
      'limit'
    );
    expect(value('F.INV(0.3,7,9)', { profile: ALL, limits: { maxRunSteps: full } })).not.toBe(
      'limit'
    );
    const dist = evaluate('F.DIST.RT(1,1000000,1000000)').steps;
    expect(
      value('F.DIST.RT(1,1000000,1000000)', { profile: ALL, limits: { maxRunSteps: dist - 1 } })
    ).toBe('limit');
  });

  test('large degrees of freedom stay inside the step bound', () => {
    for (const call of [
      'F.DIST(1,9999999999,9999999999,TRUE)',
      'F.INV(0.25,9999999999,3)',
      'F.INV.RT(0.25,3,9999999999)',
    ]) {
      const r = evaluate(call);
      expect([call, Number.isFinite(Number(r.value))]).toEqual([call, true]);
      expect(r.steps).toBeLessThan(200_000);
    }
  });

  test('fault control: each tail and each name gives a different value', () => {
    // A family that swaps the tails, or reads F.INV as F.INV.RT, fails the cases above: the
    // values of each pair differ here.
    const pairs = [
      ['F.DIST(1.5,2,5,TRUE)', 'F.DIST.RT(1.5,2,5)'],
      ['F.INV(0.3,2,5)', 'F.INV.RT(0.3,2,5)'],
      ['F.DIST(1.5,2,5,TRUE)', 'F.DIST(1.5,2,5,FALSE)'],
    ] as const;
    for (const [a, b] of pairs) expect(value(a)).not.toBe(value(b));
    // A model that ignores the truncation of the degrees of freedom would give another value.
    expect(value('F.DIST.RT(3,2.9,2.1)')).toBe(value('F.DIST.RT(3,2,2)'));
    expect(value('F.DIST.RT(3,3,2)')).not.toBe(value('F.DIST.RT(3,2,2)'));
  });
});
