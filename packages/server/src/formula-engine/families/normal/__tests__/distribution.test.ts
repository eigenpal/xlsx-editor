/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The standard normal distribution of the normal family: accuracy, symmetry, tails, the inverse,
// and the step count of each loop.
import { describe, expect, test } from 'bun:test';
import { RunCounter, resolveEngineLimits } from '../../../engine-limits';
import {
  density,
  logDensity,
  MOST_FRACTION_STEPS,
  MOST_NEWTON_STEPS,
  MOST_SERIES_TERMS,
  normalInverse,
  normalLower,
  normalTails,
} from '../distribution';

const counter = (maxRunSteps?: number) =>
  new RunCounter(resolveEngineLimits(maxRunSteps === undefined ? {} : { maxRunSteps }));

const relative = (got: number, want: number) => Math.abs(got - want) / Math.abs(want);

/**
 * The lower tail at z < 0 to 17 significant digits, from the series 1/2 + density × Σ written
 * out in exact decimal arithmetic at more than 100 digits. Each tail below is the smaller one, so
 * it keeps its relative precision.
 */
const LOWER: readonly (readonly [number, number])[] = [
  [-0.5, 0.30853753872598689636],
  [-1, 0.15865525393145705141],
  [-1.5, 0.066807201268858066004],
  [-1.9999, 0.02275553158476718707],
  [-2, 0.0227501319481792072],
  [-2.5, 0.006209665325776135167],
  [-3, 0.0013498980316300945267],
  [-5, 2.8665157187919391167e-7],
  [-8, 6.2209605742717841235e-16],
  [-10, 7.619853024160526066e-24],
  [-20, 2.7536241186062336951e-89],
];

describe('the lower and the upper tail', () => {
  test('match the decimal series within 10^-14 relative', () => {
    // The series near |z| = 2 cancels to about 0.02, which costs about 5×10^-15.
    for (const [z, want] of LOWER) {
      const c = counter();
      expect([z, relative(normalLower(z, c), want) <= 1e-14]).toEqual([z, true]);
      expect([-z, relative(normalTails(-z, c).upper, want) <= 1e-14]).toEqual([-z, true]);
    }
  });

  test('are symmetric, and sum to 1', () => {
    for (const z of [0.1, 0.7, 1.3, 1.99, 2, 2.01, 3.7, 6.2]) {
      const c = counter();
      const a = normalTails(z, c);
      const b = normalTails(-z, c);
      // Beyond 2 both come from one tail; below 2 one of them is 1 minus the other.
      if (z >= 2) expect(a.upper).toBe(b.lower);
      else expect(Math.abs(a.upper - b.lower)).toBeLessThanOrEqual(2 ** -52);
      expect(Math.abs(a.lower + a.upper - 1)).toBeLessThanOrEqual(2 ** -52);
    }
    expect(normalLower(0, counter())).toBe(0.5);
  });

  test('rise with z, across the bound between the two methods', () => {
    let last = 0;
    for (let z = -6; z <= 6; z += 0.125) {
      const p = normalLower(z, counter());
      expect(p).toBeGreaterThanOrEqual(last);
      last = p;
    }
    const below = normalLower(2 - 2 ** -50, counter());
    const at = normalLower(2, counter());
    expect(at).toBeGreaterThanOrEqual(below);
    expect(at - below).toBeLessThan(1e-15);
  });

  test('a far tail stays between the bounds density(x)/x × (1 - 1/x²) and density(x)/x', () => {
    for (const x of [12, 25, 37, 38]) {
      const q = normalTails(x, counter()).upper;
      const top = density(x) / x;
      expect(q).toBeLessThanOrEqual(top);
      expect(q).toBeGreaterThanOrEqual(top * (1 - 1 / (x * x)));
    }
    expect(normalTails(40, counter()).upper).toBe(0);
    expect(normalLower(40, counter())).toBe(1);
    expect(normalLower(Number.NEGATIVE_INFINITY, counter())).toBe(0);
    expect(normalLower(Number.POSITIVE_INFINITY, counter())).toBe(1);
    expect(normalLower(-1e300, counter())).toBe(0);
  });

  test('the density at 0 is 1/√(2π), and its logarithm has no underflow', () => {
    expect(relative(density(0), 0.3989422804014327)).toBeLessThanOrEqual(2 ** -52);
    expect(relative(density(1) / density(0), Math.exp(-0.5))).toBeLessThanOrEqual(2 ** -50);
    expect(density(40)).toBe(0);
    expect(logDensity(40)).toBeCloseTo(-800 - 0.9189385332046727, 12);
    expect(density(Number.POSITIVE_INFINITY)).toBe(0);
  });

  test('a z that is not a number is a fault of the caller', () => {
    expect(() => normalLower(Number.NaN, counter())).toThrow(RangeError);
  });
});

describe('the inverse', () => {
  test('gives back p within the spacing of the doubles near the root', () => {
    for (const p of [1e-300, 1e-100, 1e-10, 0.001, 0.025, 0.13, 0.3, 0.4999999, 0.5]) {
      // 1 - p is 1 for a p below 2^-54: only p itself is in (0, 1) then.
      for (const at of 1 - p < 1 ? [p, 1 - p] : [p]) {
        const c = counter();
        const x = normalInverse(at, c);
        const t = normalTails(x, c);
        const tail = at < 0.5 ? t.lower : t.upper;
        const want = at < 0.5 ? at : 1 - at;
        // The logarithm of the tail falls by about x for each unit of x, and one unit in the last
        // place of x is about x × 2^-52: so the tail can be off by about x² × 2^-52 relative.
        // Below |x| = 2 the upper tail is 1 minus the lower one: about 2^-53 / 0.0227 relative.
        const allowed = Math.max(1e-14, 2 * x * x * 2 ** -52);
        expect([at, relative(tail, want) <= allowed]).toEqual([at, true]);
      }
    }
  });

  test('is odd about 1/2, and 0 at 1/2', () => {
    expect(normalInverse(0.5, counter())).toBe(0);
    // 1 - p is exact for these p, so both calls solve for the same tail.
    for (const p of [2 ** -10, 0.125, 0.25, 0.375]) {
      expect(normalInverse(p, counter())).toBe(-normalInverse(1 - p, counter()));
    }
  });

  test('reaches the least double above 0 and the greatest below 1', () => {
    const low = normalInverse(5e-324, counter());
    expect(low).toBeLessThan(-38.4);
    expect(low).toBeGreaterThan(-38.5);
    const high = normalInverse(1 - 2 ** -53, counter());
    expect(high).toBeGreaterThan(8.2);
    expect(high).toBeLessThan(8.3);
  });

  test('refuses a p outside (0, 1)', () => {
    for (const p of [0, 1, -1, 2, Number.NaN]) {
      expect(() => normalInverse(p, counter())).toThrow(RangeError);
    }
  });
});

describe('steps', () => {
  test('each loop stays far below its most count', () => {
    let series = 0;
    let fraction = 0;
    for (let z = 0; z < 2; z += 0.01) {
      const c = counter();
      normalLower(z, c);
      series = Math.max(series, c.steps);
    }
    for (let z = 2; z < 40; z += 0.25) {
      const c = counter();
      normalLower(z, c);
      fraction = Math.max(fraction, c.steps);
    }
    expect(series).toBeLessThanOrEqual(40);
    expect(series).toBeLessThan(MOST_SERIES_TERMS);
    expect(fraction).toBeLessThanOrEqual(120);
    expect(fraction).toBeLessThan(MOST_FRACTION_STEPS);
    let inverse = 0;
    for (const p of [1e-300, 1e-10, 0.001, 0.1, 0.3, 0.49]) {
      const c = counter();
      normalInverse(p, c);
      inverse = Math.max(inverse, c.steps);
    }
    expect(inverse).toBeLessThanOrEqual(400);
    expect(MOST_NEWTON_STEPS * (MOST_FRACTION_STEPS + 1)).toBeLessThan(200_000);
  });

  test('each series term and each fraction step is one step', () => {
    // At 1.5 the series takes about 20 terms; at 3 the fraction takes about 50 steps.
    const a = counter();
    normalLower(1.5, a);
    expect(a.steps).toBeGreaterThanOrEqual(15);
    const b = counter();
    normalLower(3, b);
    expect(b.steps).toBeGreaterThanOrEqual(40);
    const c = counter();
    normalLower(0, c);
    expect(c.steps).toBe(1);
  });

  test('the run counter stops a loop before it passes the budget', () => {
    expect(() => normalLower(2, counter(50))).toThrow();
    expect(() => normalInverse(0.001, counter(100))).toThrow();
    const c = counter(1000);
    normalInverse(0.001, c);
    expect(c.steps).toBeLessThanOrEqual(1000);
  });
});
