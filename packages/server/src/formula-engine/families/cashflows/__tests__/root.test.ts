/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The rates of IRR (ECMA-376 Part 1, 18.17.7.173) and XIRR (18.17.7.349) against an exact
// oracle. A double is a fraction with a power of two below it, so the sum of the discounted amounts,
// multiplied by a positive power of the growth factor, is an exact integer. Its sign on
// each side of a rate proves that the root lies between them. The oracle shares no code with
// the family. The second part holds the work of a call and the steps that lists share.
import { describe, expect, test } from 'bun:test';
import type { MemoryCell } from '../../../__tests__/memory-source';
import { RunCounter, resolveEngineLimits } from '../../../engine-limits';
import {
  increasingRoot,
  listPass,
  MAX_LIST_STEPS,
  MAX_PASSES,
  recallRate,
  rememberRate,
} from '../root';
import { cf, evalCf, num, numberOf } from './cashflow-eval';

/** A positive double as an integer over a power of two. */
function fraction(x: number): [bigint, number] {
  let shift = 0;
  let n = x;
  while (!Number.isInteger(n)) {
    n *= 2;
    shift += 1;
  }
  return [BigInt(n), shift];
}

/** The sign of the sum of amount x growth^(last - time), exactly. Each time is a whole number. */
function exactSign(flows: readonly (readonly [number, bigint])[], growth: number): number {
  const [g, shift] = fraction(growth);
  let sum = 0n;
  let at = flows[0]![0];
  // Horner's rule on the numerator. The denominator 2^(shift x time) goes to each amount.
  for (const [time, amount] of flows) {
    sum = sum * g ** BigInt(time - at) + (amount << BigInt(shift * (time - flows[0]![0])));
    at = time;
  }
  return sum === 0n ? 0 : sum > 0n ? 1 : -1;
}

/**
 * The root of `flows` lies within `tolerance` of the growth factor, relative to it, or within the
 * spacing of doubles near a rate of -1, which bounds the digits of a growth factor near zero.
 */
function proves(flows: readonly (readonly [number, bigint])[], growth: number, tolerance: number) {
  const distance = Math.max(growth * tolerance, 2.3e-16);
  const below = exactSign(flows, growth - distance);
  const above = exactSign(flows, growth + distance);
  expect(below * above).toBe(-1);
}

/** Cells K1, K2 and so on with the values. */
const column = (values: readonly number[], name = 'K'): Record<string, MemoryCell> =>
  Object.fromEntries(values.map((v, i) => [`${name}${i + 1}`, v]));

/** A repeatable sequence of values from 0 to below 1. */
function sequence(seed: number) {
  let state = seed;
  return () => (state = (state * 48271) % 2147483647) / 2147483647;
}

describe('IRR against exact sums', () => {
  // For three equally spaced flows (18.17.7.173), the last payment
  // equals the investment times the square of the growth factor.
  // The cash flows and the expected rates use only integer inputs.
  test('ten thousand two-period investments recover the rate and balance', () => {
    const investment = 100_000_000;
    for (let k = 1; k <= 10_000; k += 1) {
      const payment = (10_000 + k) ** 2;
      const rate = num('IRR(K1:K3)', column([-investment, 0, payment]));
      const growth = 1 + rate;
      expect(Math.abs(rate - k / 10_000)).toBeLessThan(4e-15);
      expect(Math.abs(payment / (growth * growth) - investment)).toBeLessThan(1e-6);
      proves(
        [
          [0, -BigInt(investment)],
          [2, BigInt(payment)],
        ],
        growth,
        4e-15
      );
    }
  });

  // The payment is a whole number, so the exact rate is near the rate of the loan.
  const loans = [
    [60, 0.005],
    [84, 0.0025],
    [120, 0.005],
    [240, 0.005],
    [360, 0.005],
    [360, 0.03],
    [1200, 0.0001],
  ] as const;
  for (const [periods, rate] of loans)
    test(`a loan of ${periods} payments near ${rate} for each period`, () => {
      const principal = 200000000;
      const paid = Math.round((principal * rate) / (1 - (1 + rate) ** -periods));
      const values = [principal, ...Array<number>(periods).fill(-paid)];
      const cells = column(values);
      const flows = values.map((v, i) => [i, BigInt(v)] as const);
      const range = `K1:K${values.length}`;
      const found = num(`IRR(${range})`, cells);
      expect(Math.abs(found - rate)).toBeLessThan(1e-7);
      proves(flows, 1 + found, 4e-15);
      // The guess is an estimate of the same rate, not a choice between rates.
      for (const guess of [-0.5, 0, 0.005, 0.1, 1])
        expect(num(`IRR(${range},${guess})`, cells)).toBe(found);
    });

  test('a loan in which most of the principal is lost', () => {
    const found = num('IRR({-1000,1,1,1})');
    proves(
      [
        [0, -1000n],
        [1, 1n],
        [2, 1n],
        [3, 1n],
      ],
      1 + found,
      1e-14
    );
    expect(found).toBeCloseTo(-0.896322674370506, 13);
  });

  test('an investment that returns its cost has a rate of exactly zero', () => {
    expect(num('IRR({-1000,500,500})')).toBe(0);
    expect(num('XIRR({-100,60,40},{38718,38800,39083})')).toBe(0);
  });

  test('random lists with one change of sign, from large losses to large gains', () => {
    const next = sequence(20261222);
    for (let i = 0; i < 250; i += 1) {
      const early = 1 + Math.floor(next() * 12);
      const late = 1 + Math.floor(next() * 40);
      const scale = 10 ** Math.floor(next() * 7);
      const values = Array.from(
        { length: early + late },
        (_, k) =>
          (k < early ? -1 : 1) * (1 + Math.floor(next() * 1000)) * (k < early ? scale : 1000)
      );
      if (next() < 0.5) for (let k = 0; k < values.length; k += 1) values[k] = -values[k]!;
      const run = evalCf(`IRR(K1:K${values.length})`, column(values));
      const found = numberOf(run);
      expect([values, Number.isFinite(found)]).toEqual([values, true]);
      proves(
        values.map((v, k) => [k, BigInt(v)] as const),
        1 + found,
        2e-14
      );
    }
  });

  test('a two-period return keeps a tiny gain or loss when growth rounds to one', () => {
    const principal = 2 ** 54;
    for (const sign of [-1, 1]) {
      const cells = column([-principal, sign, principal]);
      expect(num('IRR(K1:K3)', cells)).toBe(sign * 2 ** -55);
    }
  });

  test('large losses and gains work in both payment directions and after leading zeros', () => {
    for (const [start, middle, last, rate] of [
      [-8, -2, 1, -0.75],
      [-16, 2, 0.5, -0.75],
      [-4, 0, 1, -0.5],
      [-(2 ** 100), 0, 1, 2 ** -50 - 1],
      [-1, 3, 4, 3],
      [-1, -1, 12, 2],
    ] as const) {
      for (const direction of [-1, 1]) {
        const cells = column([0, direction * start, direction * middle, direction * last]);
        expect(num('IRR(K1:K4)', cells)).toBe(rate);
      }
    }
  });

  test('a guess that the committed cases reject still has to settle', () => {
    // From guess 2 the first step leaves the domain (`cashflows-record.test.ts`).
    expect(cf('IRR({-100,110},2)')).toBe('function-not-calculated IRR (IRR no-convergence)');
    expect(cf('IRR({-100,110},-1)')).toBe('function-not-calculated IRR (IRR no-convergence)');
    // From guess 2 this one settles on the rate of 300 percent.
    expect(num('IRR({-1,1,12},2)')).toBeCloseTo(3, 13);
  });

  test('values with several changes of sign, and rates past the double range, stay open', () => {
    expect(cf('IRR({100,-230,132})')).toBe('function-not-calculated IRR (IRR multiple-roots)');
    expect(cf('IRR({-1E-300,1E300,0,1})')).toBe('function-not-calculated IRR (IRR no-convergence)');
    expect(cf('IRR({-1E300,0,1E-300,0,1E-300})')).toBe(
      'function-not-calculated IRR (IRR no-convergence)'
    );
  });

  test('amounts near the largest double keep a finite sum', () => {
    expect(num('IRR({-1E308,-1E308,1.5E308,1.5E308})')).toBeCloseTo(Math.sqrt(1.5) - 1, 14);
    expect(num('XIRR({-1E308,-1E308,1.5E308,1.5E308},{38718,38718,39083,39083})')).toBeCloseTo(
      0.5,
      14
    );
  });
});

describe('XIRR against exact sums', () => {
  test('dates of any distance, in any order after the first', () => {
    const next = sequence(349);
    for (let i = 0; i < 12; i += 1) {
      // The growth of one day is the 365th root of the growth of one year.
      const days = [0];
      while (days.length < 6) days.push(days[days.length - 1]! + 1 + Math.floor(next() * 90));
      const values = days.map((_, k) => (k < 2 ? -1 : 1) * (100 + Math.floor(next() * 900)));
      const cells = {
        ...column([values[0]!, ...values.slice(1).reverse()]),
        ...column(
          [days[0]!, ...days.slice(1).reverse()].map((d) => d + 40000),
          'L'
        ),
      };
      const found = num('XIRR(K1:K6,L1:L6)', cells);
      proves(
        days.map((d, k) => [d, BigInt(values[k]!)] as const),
        Math.pow(1 + found, 1 / 365),
        1e-15
      );
    }
  });

  test('a monthly loan by dates agrees with the plain sum of 18.17.7.349', () => {
    const days = Array.from({ length: 361 }, (_, k) => 40000 + Math.round(k * 30.4375));
    const values = [200000, ...Array<number>(360).fill(-1199.1)];
    const found = num('XIRR(K1:K361,L1:L361)', { ...column(values), ...column(days, 'L') });
    const sum = (rate: number) =>
      values.reduce((s, v, k) => s + v / Math.pow(1 + rate, (days[k]! - 40000) / 365), 0);
    expect(found).toBeGreaterThan(0.06);
    expect(Math.sign(sum(found - 1e-12)) * Math.sign(sum(found + 1e-12))).toBe(-1);
  });
});

describe('the steps of a list', () => {
  const steps = (n: number) => {
    const values = [-n * 80, ...Array.from({ length: n - 1 }, (_, i) => 100 + (i % 7))];
    const cells = {
      ...column(values),
      ...column(
        values.map((_, i) => 40000 + i),
        'L'
      ),
    };
    const run = evalCf(`XIRR(K1:K${n},L1:L${n})`, cells);
    expect(Number.isFinite(numberOf(run))).toBe(true);
    return run.steps;
  };

  test('XIRR reads both lists, groups them once, and visits each amount in at most eight passes', () => {
    for (const n of [200, 2000]) {
      const passes = (steps(n) - 2 * n) / n;
      expect(passes).toBeGreaterThan(2);
      expect(passes).toBeLessThan(9.1);
    }
  });

  test('a solution has a fixed largest count of passes', () => {
    expect(MAX_PASSES).toBe(32);
    // The exponential has no zero. Its step stays at one on every pass.
    let calls = 0;
    const noRoot = increasingRoot((x) => {
      calls += 1;
      return { value: Math.exp(x), slope: Math.exp(x) };
    }, 1);
    expect(noRoot).toBeUndefined();
    expect(calls).toBe(MAX_PASSES);
    const run = evalCf('IRR({-1E300,0,1E-300,0,1E-300})');
    expect(run.steps).toBeLessThan(20 + 5 * (MAX_PASSES + 1));
  });

  test('a list that needs more than the shared steps is open, and stays inside them', () => {
    const n = 20000;
    const values = [2e6, ...Array<number>(n - 1).fill(-300)];
    const run = evalCf(`IRR(K1:K${n})`, column(values));
    expect(run.text).toBe('function-not-calculated IRR (IRR list-steps)');
    expect(run.steps).toBeLessThanOrEqual(n + 10 + MAX_LIST_STEPS);
  });

  test('the shared steps count once on the run and never pass their part', () => {
    const counter = new RunCounter(resolveEngineLimits());
    expect(listPass(counter, MAX_LIST_STEPS - 10)).toBe(true);
    expect(listPass(counter, 11)).toBe(false);
    expect(listPass(counter, 10)).toBe(true);
    expect(listPass(counter, 1)).toBe(false);
    expect(counter.steps).toBe(MAX_LIST_STEPS);
    // Another run has its own part, and the cap of the run comes first.
    expect(listPass(new RunCounter(resolveEngineLimits()), 1)).toBe(true);
    const short = new RunCounter(resolveEngineLimits({ maxRunSteps: 5 }));
    expect(() => listPass(short, 6)).toThrow();
  });

  test('a list that the run solved costs one comparison, and only an equal list has its rate', () => {
    const counter = new RunCounter(resolveEngineLimits());
    const amounts = [-100, 40, 50, 60];
    const days = [0, 10, 20, 30];
    rememberRate(counter, [amounts, days], 0.25);
    const recall = (...columns: number[][]) => {
      const before = counter.steps;
      return [recallRate(counter, columns), counter.steps - before];
    };
    expect(recall([...amounts], [...days])).toEqual([0.25, 4]);
    // A difference in the middle needs the comparison. One at an end, in the length or in the
    // count of columns does not.
    expect(recall([-100, 40, 51, 60], days)).toEqual([undefined, 4]);
    expect(recall(amounts, [0, 10, 21, 30])).toEqual([undefined, 4]);
    expect(recall([-100, 40, 50, 61], days)).toEqual([undefined, 0]);
    expect(recall([-100, 40, 50], [0, 10, 20])).toEqual([undefined, 0]);
    expect(recall(amounts)).toEqual([undefined, 0]);
    // Another run starts with no list, and the fifth list replaces the first one.
    expect(recallRate(new RunCounter(resolveEngineLimits()), [amounts, days])).toBeUndefined();
    for (let i = 1; i <= 4; i += 1) rememberRate(counter, [[-i, 2 * i]], 1);
    expect(recall(amounts, days)).toEqual([undefined, 0]);
    expect(recall([-1, 2])).toEqual([1, 2]);
  });

  test('a comparison is refused when the shared steps have no room for it', () => {
    const counter = new RunCounter(resolveEngineLimits());
    rememberRate(counter, [[-1, 1, 1]], 0.5);
    expect(listPass(counter, MAX_LIST_STEPS - 2)).toBe(true);
    expect(recallRate(counter, [[-1, 1, 1]])).toBeUndefined();
    expect(counter.steps).toBe(MAX_LIST_STEPS - 2);
  });

  test('a root over a span past the digits of a double settles on its last digits', () => {
    const root = (span: number) =>
      increasingRoot((x) => ({ value: Math.expm1(x) - 0.05, slope: Math.exp(x) }), span);
    expect(root(1)).toBeCloseTo(Math.log1p(0.05), 15);
    expect(root(1e12)).toBeCloseTo(Math.log1p(0.05), 15);
  });
});
