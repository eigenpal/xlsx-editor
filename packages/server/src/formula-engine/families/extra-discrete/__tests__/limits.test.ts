/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The work of the extra discrete family on the run counter, and the consistency of its sums on
// large arguments, where no exact fraction is cheap to work out.
import { describe, expect, test } from 'bun:test';
import { calc, value } from './harness';

const num = (text: string) => Number(value(text));

describe('extra discrete family: work', () => {
  test('one step for each term of a range sum', () => {
    // Four nodes and one term, whose exact coefficient C(60, 48) counts 12 factors.
    expect(calc('BINOM.DIST.RANGE(60,0.75,48)').steps).toBe(4 + 1 + 12);
    // Five nodes; the first term at the mode 45, with 15 factors; then five terms up to 50.
    expect(calc('BINOM.DIST.RANGE(60,0.75,45,50)').steps).toBe(5 + 1 + 15 + 5);
  });

  test('a sum stops when the rest of its side is negligible', () => {
    // A million trials: the terms that matter lie within a few thousand counts of the mode.
    const half = calc('BINOM.DIST.RANGE(1E6,0.3,0,300000)');
    expect(Math.abs(Number(half.value) - num('BINOMDIST(300000,1E6,0.3,TRUE)'))).toBeLessThan(
      1e-12
    );
    expect(half.steps).toBeLessThan(20_000);
    const upper = calc('BINOM.DIST.RANGE(1E6,0.3,300000,1E6)');
    expect(
      Math.abs(Number(upper.value) - (1 - num('BINOMDIST(299999,1E6,0.3,TRUE)')))
    ).toBeLessThan(1e-12);
    expect(upper.steps).toBeLessThan(20_000);
    // The whole support needs no sum.
    expect(calc('BINOM.DIST.RANGE(1E15,0.3,0,1E15)')).toMatchObject({ value: '1', steps: 5 });
    const hyper = calc('HYPGEOM.DIST(1500,3000,40000,100000,TRUE)');
    expect(hyper.steps).toBeLessThan(5_000);
  });

  test('a sum whose terms near the mode pass the step cap reaches the cap', () => {
    expect(value('BINOM.DIST.RANGE(1E15,0.5,0,5E14)')).toBe('limit');
    expect(value('BINOM.DIST.RANGE(1E6,0.3,0,300000)', { limits: { maxRunSteps: 1000 } })).toBe(
      'limit'
    );
    expect(
      value('HYPGEOM.DIST(1500,3000,40000,100000,TRUE)', { limits: { maxRunSteps: 100 } })
    ).toBe('limit');
    expect(value('NEGBINOM.DIST(1E13,1E13,0.5,TRUE)')).toBe('limit');
  });

  test('a text argument counts its code units', () => {
    const number = calc('POISSON.DIST(2,5,TRUE)').steps;
    expect(calc('POISSON.DIST("2",5,TRUE)').steps).toBe(number + 1);
  });
});

describe('extra discrete family: consistency on large arguments', () => {
  test('a binomial range is the difference of two BINOMDIST tails', () => {
    for (const [n, p, low, high] of [
      [1e6, 0.3, 299000, 301000],
      [1e6, 0.3, 290000, 299000],
      [5000, 0.01, 40, 60],
    ] as const) {
      const range = num(`BINOM.DIST.RANGE(${n},${p},${low},${high})`);
      const tails =
        num(`BINOMDIST(${high},${n},${p},TRUE)`) - num(`BINOMDIST(${low - 1},${n},${p},TRUE)`);
      expect(Math.abs(range - tails)).toBeLessThanOrEqual(1e-12);
    }
  });

  test('a hypergeometric cumulative sum steps by the mass, and stays in [0, 1]', () => {
    let last = 0;
    for (let x = 1100; x <= 1300; x += 20) {
      const here = num(`HYPGEOM.DIST(${x},3000,40000,100000,TRUE)`);
      const below = num(`HYPGEOM.DIST(${x - 1},3000,40000,100000,TRUE)`);
      const mass = num(`HYPGEOMDIST(${x},3000,40000,100000)`);
      expect(Math.abs(here - below - mass)).toBeLessThanOrEqual(1e-13);
      expect(here).toBeGreaterThanOrEqual(last);
      expect(here).toBeLessThanOrEqual(1);
      last = here;
    }
  });

  test('a negative binomial cumulative sum steps by the mass', () => {
    for (const x of [0, 5, 50, 500]) {
      const here = num(`NEGBINOM.DIST(${x},20,0.1,TRUE)`);
      const below = x === 0 ? 0 : num(`NEGBINOM.DIST(${x - 1},20,0.1,TRUE)`);
      const mass = num(`NEGBINOMDIST(${x},20,0.1)`);
      expect(Math.abs(here - below - mass)).toBeLessThanOrEqual(1e-14 + 1e-12 * mass);
    }
  });
});
