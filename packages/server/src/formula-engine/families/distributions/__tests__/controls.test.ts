/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Controls, kernels and limits of the distributions family: argument counts, extension names,
// the special functions at closed forms, the step charge of each kernel term, the bounds of each
// expansion and search, and the run caps.
import { describe, expect, test } from 'bun:test';
import { RunCounter, resolveEngineLimits } from '../../../engine-limits';
import { MAX_STEPS } from '../inverse';
import { incompleteBeta, incompleteGamma, lnBeta, lnGamma, log1pmx, MAX_TERMS } from '../special';
import { run, value } from './eval';

const counter = () => new RunCounter(resolveEngineLimits());
const near = (actual: number, expected: number, rel: number) =>
  expect(Math.abs(actual - expected)).toBeLessThanOrEqual(rel * Math.abs(expected));

describe('distributions family: controls', () => {
  test('argument counts outside an entry are not calculated', () => {
    expect(value('GAMMALN()')).toBe('function-not-calculated GAMMALN');
    expect(value('BETADIST(0.5,2)')).toBe('function-not-calculated BETADIST');
    expect(value('BETADIST(0.5,2,3,0,1,1)')).toBe('function-not-calculated BETADIST');
    expect(value('TTEST({1,2},{1,2},2)')).toBe('function-not-calculated TTEST');
    expect(value('CHIDIST(1,,2)')).toBe('function-not-calculated CHIDIST');
  });

  test('the legacy map alone declines extension names', () => {
    for (const call of [
      'GAMMA(5)',
      'GAMMALN.PRECISE(4.5)',
      'BETA.DIST(0.5,2,3,TRUE)',
      'CHISQ.DIST.RT(2,2)',
      'CHISQ.TEST({1,2},{1,2})',
      'F.DIST.RT(1,2,2)',
      'T.DIST.2T(1,1)',
      'T.INV.2T(0.5,1)',
      'CONFIDENCE.T(0.05,1,10)',
    ]) {
      const name = call.slice(0, call.indexOf('('));
      expect(value(call)).toBe(`function-not-calculated ${name}`);
    }
  });

  test('an unsupported input wins over an error argument', () => {
    const cells = { A1: { f: 'B1' }, Z5: { error: '#N/A' } } as const;
    expect(run('CHIDIST(Z5,A1)', { cells }).value).toBe('input-not-calculated A1');
    expect(run('GAMMADIST(Z5,1,1,A1)', { cells }).value).toBe('input-not-calculated A1');
    expect(run('FTEST(A1:A2,{1,2})', { cells }).value).toBe('input-not-calculated A1');
  });
});

describe('distributions family: special functions at closed forms', () => {
  test('ln Γ and ln B', () => {
    near(lnGamma(0.5), 0.5723649429247001, 1e-14);
    near(lnGamma(1.5), -0.12078223763524522, 1e-13);
    near(lnGamma(30), 71.25703896716801, 1e-14);
    // B(2,3) = 1/12; B(a,1) = 1/a; ln B(15,15) = 2 ln 14! - ln 29!.
    near(lnBeta(2, 3), -2.4849066497880004, 1e-14);
    near(lnBeta(1e6, 1), -13.815510557964274, 1e-14);
    near(lnBeta(15, 15), -20.874596601690655, 1e-13);
  });

  test('log1p(u) - u, and tails that add to 1', () => {
    near(log1pmx(1e-3, counter()), -4.996669164668332e-7, 1e-14);
    near(log1pmx(2, counter()), Math.log(3) - 2, 1e-15);
    // Each term of the series counts one step, up to its bound.
    const terms = counter();
    log1pmx(0.1, terms);
    expect(terms.steps).toBeGreaterThan(5);
    expect(terms.steps).toBeLessThanOrEqual(59);
    const gamma = incompleteGamma(2.5, 3, counter())!;
    expect(gamma.lower + gamma.upper).toBe(1);
    const beta = incompleteBeta(2, 3, 0.25, 0.75, counter())!;
    near(beta.lower, 0.26171875, 1e-14);
    // I_x(1/2, 1/2) = (2/π) asin(√x): a tiny x that its logarithm gives keeps its tail.
    // x = 1E-400 underflows; its logarithm is -400 ln 10.
    const tiny = incompleteBeta(0.5, 0.5, 0, 1, counter(), -921.0340371976183)!;
    near(tiny.lower, 6.366197723675814e-201, 1e-12);
  });
});

describe('distributions family: precision and range', () => {
  test('GAMMALN keeps its relative precision near its zeros at 1 and 2', () => {
    // ln Γ(1 + u) = -γu + π²u²/12 - … and ln Γ(2 + u) = (1 - γ)u + (π²/6 - 1)u²/2 - ….
    const euler = 0.5772156649015329;
    for (const u of [2 ** -20, -(2 ** -20), 2 ** -30]) {
      near(Number(run(`GAMMALN(${1 + u})`).value), -euler * u + (Math.PI ** 2 / 12) * u * u, 1e-12);
      const second = (Math.PI ** 2 / 6 - 1) / 2;
      near(Number(run(`GAMMALN(${2 + u})`).value), (1 - euler) * u + second * u * u, 1e-12);
    }
  });

  test('a quantile near the least double, and the nearest number below it (18.17.5.4)', () => {
    // P(a, x) = x^a / Γ(a + 1) for a small x: with a = 1/500, x is (Γ(1.002)/2)^500.
    near(Number(run('GAMMAINV(0.5,0.002,1)').value), 1.7180439936474868e-151, 1e-12);
    // The scale applies before the result leaves the range: 1E-320 times 1E100 keeps its digits.
    const [small, scaled] = ['GAMMAINV(1E-160,0.5,1)', 'GAMMAINV(1E-160,0.5,1E100)'];
    near(Number(run(small).value), (Math.PI / 4) * 1e-320, 1e-3);
    near(Number(run(scaled).value), (Math.PI / 4) * 1e-220, 1e-12);
    expect(run('GAMMAINV(0.5,0.0001,1)').value).toBe('0');
    expect(run('BETAINV(0.5,0.0001,1)').value).toBe('0');
    // FINV of a small probability is past the range, not 0: 18.17.7.121 gives #N/A.
    expect(run('FINV(1E-200,5,1)').value).toBe('#N/A');
  });

  test('the density of a value far past the scale is 0', () => {
    expect(run('GAMMADIST(1E300,1,1E-10,FALSE)').value).toBe('0');
    expect(run('GAMMADIST(1E300,1,1E-10,TRUE)').value).toBe('1');
  });

  test('equal large degrees of freedom have the median 1', () => {
    near(Number(run('FDIST(1,1E6,1E6)').value), 0.5, 1e-12);
    near(Number(run('FDIST(1,1E9,1E9)').value), 0.5, 1e-10);
  });

  test('an argument that is not a definite integer is refused', () => {
    // 0.57*100 is 56.99999999999999, and 57 at 15 significant digits (18.17.7.321).
    const df = '0.57*100';
    for (const [name, args] of [
      ['TDIST', `2,${df},1`],
      ['TINV', `0.05,${df}`],
      ['FDIST', `2,${df},5`],
      ['FINV', `0.05,5,${df}`],
      ['CHIDIST', `2,${df}`],
      ['CHIINV', `0.05,${df}`],
      ['TDIST', '2,5,1.9999999999999998'],
      ['TTEST', '{1,2,3},{2,2,5},2,2.9999999999999996'],
    ] as const)
      expect(run(`${name}(${args})`).value).toBe(`function-not-calculated ${name}`);
    // A stated error does not depend on the degrees of freedom.
    expect(run(`TDIST(-1,${df},1)`).value).toBe('#NUM!');
    expect(run(`CHIINV(2,${df})`).value).toBe('#NUM!');
  });
});

describe('distributions family: work and limits', () => {
  test('each kernel term counts one step, and an expansion stops after its bound', () => {
    // The call node, two argument nodes, and MAX_TERMS series terms: then the call is refused.
    expect(MAX_TERMS).toBe(10_000);
    expect(run('CHIDIST(1E+9,1E+9)')).toMatchObject({
      value: 'function-not-calculated CHIDIST',
      steps: 3 + 10_000,
    });
    // The same work stops at a smaller cap, with no value.
    expect(run('CHIDIST(1E+9,1E+9)', { limits: { maxRunSteps: 5000 } }).value).toBe('limit');
    // An inverse whose distribution does not converge is refused too.
    expect(run('CHIINV(0.5,2000000000)').value).toBe('function-not-calculated CHIINV');
  });

  test('a search has a bound, and a cap stops it with no value', () => {
    expect(MAX_STEPS).toBe(200);
    const full = run('CHIINV(0.3,7)').steps;
    expect(run('CHIINV(0.3,7)', { limits: { maxRunSteps: full - 1 } }).value).toBe('limit');
    expect(run('CHIINV(0.3,7)', { limits: { maxRunSteps: full } }).value).not.toBe('limit');
  });

  test('a sample test reads each existing cell once, one step each', () => {
    const small = run('FTEST({1,2,3},{1,2,4})').steps;
    const large = run('FTEST({1,2,3,4},{1,2,4})').steps;
    // One more item: one step where the array is built, and one where it is read.
    expect(large - small).toBeGreaterThanOrEqual(2);
    const cells = { A1: 1, A2: 2, A3: 3, C1: 1, C2: 2, C3: 4 } as const;
    const one = run('FTEST(A1:A3,C1:C3)', { cells });
    near(Number(one.value), 0.6, 1e-14);
    const capped = run('FTEST(A1:A3,C1:C3)', { cells, limits: { maxRunSteps: 6 } });
    expect(capped.value).toBe('limit');
  });
});
