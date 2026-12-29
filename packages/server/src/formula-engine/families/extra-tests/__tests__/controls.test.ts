/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Controls and limits of the extra-tests family: its names, argument counts and empty arguments,
// the order of stopping values, the agreement with each reused legacy call, round trips of each
// inverse, the step charge of each reused kernel and search, and the run caps.
import { describe, expect, test } from 'bun:test';
import { MAX_STEPS } from '../../distributions/inverse';
import { MAX_TERMS } from '../../distributions/special';
import { entries as distributions } from '../../distributions';
import { entries } from '../index';
import { run, value } from './eval';

const NAMES = [
  'CHISQ.DIST',
  'CHISQ.DIST.RT',
  'CHISQ.INV',
  'CHISQ.INV.RT',
  'CHISQ.TEST',
  'T.DIST',
  'T.DIST.2T',
  'T.DIST.RT',
  'T.INV',
  'T.INV.2T',
  'T.TEST',
];

const number = (text: string) => {
  const n = Number(value(text));
  if (!Number.isFinite(n)) throw new Error(`${text}: ${value(text)}`);
  return n;
};

describe('extra-tests family: names and argument counts', () => {
  test('the map has the eleven dotted names, and the distributions map has none of them', () => {
    expect([...entries().keys()].sort()).toEqual(NAMES);
    const legacy = distributions();
    expect(NAMES.filter((name) => legacy.has(name))).toEqual([]);
  });

  test('a stored name with the extension prefix calls the same entry', () => {
    expect(value('_xlfn.T.DIST(0.3,1,TRUE)')).toBe(value('T.DIST(0.3,1,TRUE)'));
    expect(value('_xlfn.CHISQ.TEST({1,2},{2,1})')).toBe(value('CHISQ.TEST({1,2},{2,1})'));
  });

  test('argument counts outside an entry, and empty arguments, are not calculated', () => {
    for (const call of [
      'T.DIST(1,1)',
      'T.DIST(1,1,TRUE,1)',
      'T.DIST.2T(1)',
      'T.DIST.RT(1,1,1)',
      'T.INV(0.5)',
      'T.INV.2T(0.5,1,1)',
      'T.TEST({1,2},{1,2},2)',
      'CHISQ.DIST(1,1)',
      'CHISQ.DIST.RT(1)',
      'CHISQ.INV(0.5,1,1)',
      'CHISQ.INV.RT(0.5)',
      'CHISQ.TEST({1,2})',
      'T.DIST(1,,TRUE)',
      'T.DIST(1,1,)',
      'CHISQ.INV(,2)',
      'T.TEST({1,2},{1,2},,1)',
    ]) {
      const name = call.slice(0, call.indexOf('('));
      expect([call, value(call)]).toEqual([call, `function-not-calculated ${name}`]);
    }
  });

  test('an unsupported input wins over an error argument', () => {
    const cells = { A1: { f: 'B1' }, Z5: { error: '#N/A' } } as const;
    for (const call of [
      'T.DIST(Z5,A1,TRUE)',
      'T.DIST(Z5,1,A1)',
      'T.DIST.RT(Z5,A1)',
      'T.DIST.2T(Z5,A1)',
      'T.INV(Z5,A1)',
      'T.INV.2T(Z5,A1)',
      'CHISQ.DIST(Z5,1,A1)',
      'CHISQ.DIST.RT(Z5,A1)',
      'CHISQ.INV(Z5,A1)',
      'CHISQ.INV.RT(Z5,A1)',
      'CHISQ.TEST(A1:A2,{1,2})',
      'T.TEST({1,2},A1:A2,2,1)',
    ])
      expect([call, run(call, { cells }).value]).toEqual([call, 'input-not-calculated A1']);
  });

  test('a one-value parameter takes the implicit intersection of a reference', () => {
    // The formula cell is S!H2, so Y1:Y3 meets Y2 = 2: F(2) = 1/2 + atan(2)/π.
    expect(number('T.DIST(Y1:Y3,1,TRUE)')).toBeCloseTo(0.8524163823495667, 14);
    expect(value('T.DIST.2T({1,2},1)')).toBe(value('TDIST({1,2},1,2)'));
    expect(value('CHISQ.DIST.RT({2,9},2)')).toBe(value('CHIDIST({2,9},2)'));
  });
});

describe('extra-tests family: agreement with the reused legacy calls', () => {
  test('each reused call gives the same value', () => {
    for (const [call, legacy] of [
      ['T.DIST.2T(1.3,4)', 'TDIST(1.3,4,2)'],
      ['T.DIST.RT(1.3,4)', 'TDIST(1.3,4,1)'],
      ['T.INV.2T(0.07,6)', 'TINV(0.07,6)'],
      // 1 - 0.875 is exact, so T.INV reuses TINV at 0.25.
      ['T.INV(0.875,6)', 'TINV(0.25,6)'],
      ['T.TEST({1,4,2,8},{2,2,5,1},1,2)', 'TTEST({1,4,2,8},{2,2,5,1},1,2)'],
      ['CHISQ.DIST.RT(3.7,5)', 'CHIDIST(3.7,5)'],
      ['CHISQ.INV.RT(0.2,5)', 'CHIINV(0.2,5)'],
      ['CHISQ.TEST({4,6;5,9},{5,5;6,8})', 'CHITEST({4,6;5,9},{5,5;6,8})'],
    ])
      expect([call, value(call!)]).toEqual([call, value(legacy!)]);
  });

  test('the tails are symmetric and complementary', () => {
    for (const [x, k] of [
      [0.4, 1],
      [2.5, 3],
      [7, 30],
      [1e-8, 5],
    ] as const) {
      expect(value(`T.DIST(${-x},${k},TRUE)`)).toBe(value(`T.DIST.RT(${x},${k})`));
      expect(value(`T.DIST.RT(${-x},${k})`)).toBe(value(`T.DIST(${x},${k},TRUE)`));
      const sum = number(`T.DIST(${x},${k},TRUE)`) + number(`T.DIST.RT(${x},${k})`);
      expect(Math.abs(sum - 1)).toBeLessThanOrEqual(2 ** -52);
    }
    for (const [x, k] of [
      [0.2, 1],
      [9, 4],
      [80, 60],
    ] as const) {
      const sum = number(`CHISQ.DIST(${x},${k},TRUE)`) + number(`CHISQ.DIST.RT(${x},${k})`);
      expect(Math.abs(sum - 1)).toBeLessThanOrEqual(2 ** -52);
    }
  });

  test('each inverse returns to its probability', () => {
    for (const [p, k] of [
      [0.01, 1],
      [0.3, 7],
      [0.8, 25],
      [1e-6, 4],
    ] as const) {
      const x = value(`T.INV(${p},${k})`);
      expect(Math.abs(number(`T.DIST(${x},${k},TRUE)`) - p)).toBeLessThanOrEqual(1e-13 * p);
      const two = value(`T.INV.2T(${p},${k})`);
      expect(Math.abs(number(`T.DIST.2T(${two},${k})`) - p)).toBeLessThanOrEqual(1e-13 * p);
    }
    for (const [p, k, rel] of [
      [1e-9, 3, 1e-12],
      [0.3, 7, 1e-12],
      [0.999, 50, 1e-12],
      // The search stops at a relative step of 1E-14 in x. Near x = 1E+6 the density times x is
      // about 280, so the probability keeps only about 3E-12 of its precision.
      [0.5, 1000000, 1e-11],
    ] as const) {
      const x = value(`CHISQ.INV(${p},${k})`);
      expect(Math.abs(number(`CHISQ.DIST(${x},${k},TRUE)`) - p)).toBeLessThanOrEqual(rel * p);
      const rt = value(`CHISQ.INV.RT(${p},${k})`);
      expect(Math.abs(number(`CHISQ.DIST.RT(${rt},${k})`) - p)).toBeLessThanOrEqual(rel * p);
    }
  });
});

describe('extra-tests family: work and limits', () => {
  test('a reused entry counts the same steps as its legacy call', () => {
    for (const [call, legacy] of [
      ['CHISQ.DIST.RT(3.7,5)', 'CHIDIST(3.7,5)'],
      ['CHISQ.TEST({4,6;5,9},{5,5;6,8})', 'CHITEST({4,6;5,9},{5,5;6,8})'],
      ['T.TEST({1,4,2,8},{2,2,5,1},2,1)', 'TTEST({1,4,2,8},{2,2,5,1},2,1)'],
      ['CHISQ.INV.RT(1E-300,2)', 'CHIINV(1E-300,2)'],
    ])
      expect([call, run(call!).steps]).toEqual([call, run(legacy!).steps]);
  });

  test('a kernel that does not converge in its bound is refused with the extension name', () => {
    expect(MAX_TERMS).toBe(10_000);
    // The call node, the argument nodes, and MAX_TERMS series terms.
    expect(run('CHISQ.DIST.RT(1E+9,1E+9)')).toMatchObject({
      value: 'function-not-calculated CHISQ.DIST.RT',
      steps: 3 + 10_000,
    });
    expect(run('CHISQ.DIST(1E+9,1E+9,TRUE)')).toMatchObject({
      value: 'function-not-calculated CHISQ.DIST',
      steps: 4 + 10_000,
    });
    expect(value('CHISQ.INV(0.5,2000000000)')).toBe('function-not-calculated CHISQ.INV');
    expect(value('CHISQ.INV.RT(0.5,2000000000)')).toBe('function-not-calculated CHISQ.INV.RT');
    expect(run('CHISQ.DIST.RT(1E+9,1E+9)', { limits: { maxRunSteps: 5000 } }).value).toBe('limit');
  });

  test('a quantile below the least double is 0, the nearest number (18.17.5.4)', () => {
    // P(X <= x) = √(2x/π) to first order, so the quantile is π/2 · 1E-600, then 1E-300 · π/2.
    expect(run('CHISQ.INV(1E-300,1)')).toMatchObject({ value: '0', steps: 3 });
    const small = Number(run('CHISQ.INV(1E-150,1)').value);
    expect(Math.abs(small / ((Math.PI / 2) * 1e-300) - 1)).toBeLessThan(1e-12);
  });

  test('finite tail quantiles fit the search budget', () => {
    // For one degree, the lower tail is asymptotic to 1/(π|x|).
    // For three degrees, both tails together approach 4√3/(πx³).
    // The relative remainders are of order 1/x² in both cases.
    for (const [call, expected] of [
      ['T.INV(1E-300,1)', -1 / (Math.PI * 1e-300)],
      ['T.INV.2T(1E-300,3)', Math.cbrt((4 * Math.sqrt(3)) / (Math.PI * 1e-300))],
    ] as const) {
      const { value: result, steps } = run(call);
      expect(Math.abs(Number(result) / expected - 1)).toBeLessThan(1e-12);
      expect(steps).toBeLessThan(MAX_STEPS);
      expect(run(call, { limits: { maxRunSteps: steps - 1 } }).value).toBe('limit');
    }
  });

  test('a run cap stops each search and kernel with no value', () => {
    for (const call of [
      'CHISQ.INV(0.3,7)',
      'CHISQ.INV.RT(0.3,7)',
      'T.INV(0.3,7)',
      'T.INV.2T(0.3,7)',
      'T.DIST(1.3,4,TRUE)',
      'CHISQ.DIST(3.7,5,TRUE)',
    ]) {
      const full = run(call).steps;
      expect([call, run(call, { limits: { maxRunSteps: full - 1 } }).value]).toEqual([
        call,
        'limit',
      ]);
      expect(run(call, { limits: { maxRunSteps: full } }).value).not.toBe('limit');
    }
  });
});
