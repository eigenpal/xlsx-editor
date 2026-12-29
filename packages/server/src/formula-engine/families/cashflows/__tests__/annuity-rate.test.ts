/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// RATE (ECMA-376 Part 1, 18.17.7.270) against an exact oracle, and the growth of FV and PV
// (18.17.7.129 and 18.17.7.263) against exact powers. A double is a fraction with a power of
// two below it, so the annuity relation times a positive number is an exact integer. Its sign on
// each side of a rate proves that the root lies between them. The oracle shares no code with
// the family.
import { describe, expect, test } from 'bun:test';
import { RunCounter, resolveEngineLimits } from '../../../engine-limits';
import { futureValue } from '../balance';
import { fixedPoint, GROWTH_ERROR, MAX_PAIR_LOG, pairGrowth } from '../compound';
import { cf, evalCf, GRID, num, numberOf } from './cashflow-eval';

const OPEN = 'function-not-calculated RATE (RATE no-convergence)';

/** A double as an integer over a power of two. */
function fraction(x: number): readonly [bigint, number] {
  let n = x;
  let shift = 0;
  while (!Number.isInteger(n)) {
    n *= 2;
    shift += 1;
  }
  return [BigInt(n), shift];
}

type Terms = readonly [n: number, pmt: number, pv: number, fv: number, type: number];

/** The sign of the balance after `n` periods at a growth factor, by Horner's rule on integers. */
function exactSign([n, pmt, pv, fv, type]: Terms, growth: number): number {
  const parts = [pmt, pv, fv].map(fraction);
  const shift = Math.max(...parts.map(([, s]) => s));
  const [paid, first, last] = parts.map(([v, s]) => v << BigInt(shift - s)) as [
    bigint,
    bigint,
    bigint,
  ];
  const [g, s] = fraction(growth);
  let sum = 0n;
  for (let k = 0; k <= n; k += 1) {
    let amount = 0n;
    if (k === 0) amount += first;
    if (k === n) amount += last;
    if (type === 1 ? k < n : k > 0) amount += paid;
    sum = sum * g + (amount << BigInt(s * k));
  }
  return sum === 0n ? 0 : sum > 0n ? 1 : -1;
}

/** The root lies within `tolerance` of the growth factor, or within the spacing near -1. */
function proves(terms: Terms, rate: number, tolerance = 4e-15) {
  const growth = 1 + rate;
  const distance = Math.max(growth * tolerance, 2.3e-16);
  const signs = exactSign(terms, growth - distance) * exactSign(terms, growth + distance);
  expect([terms, rate, signs]).toEqual([terms, rate, -1]);
}

const rateOf = (terms: Terms, guess?: number) =>
  num(`RATE(${terms.join(',')}${guess === undefined ? '' : `,${guess}`})`);

/** The balance after each payment at a rate, which this file counts period by period. */
function balanceOf(rate: number, n: number, paid: number, first: number, type: number) {
  let balance = first;
  for (let i = 0; i < n; i += 1)
    balance = type === 1 ? (balance + paid) * (1 + rate) : balance * (1 + rate) + paid;
  return balance;
}

/** A repeatable sequence of values from 0 to below 1. */
function sequence(seed: number) {
  let state = seed;
  return () => (state = (state * 48271) % 2147483647) / 2147483647;
}

describe('RATE of amounts with one change of sign', () => {
  test('savings plans that the iteration from 10 percent cannot solve', () => {
    for (const terms of [
      [240, -200, 0, 100000, 0],
      [480, -100, 0, 500000, 0],
      [360, -500, -1000, 1000000, 0],
      [360, -500, -1000, 1000000, 1],
    ] as const)
      proves(terms, rateOf(terms));
    expect(num('RATE(240,-200,0,100000)')).toBeCloseTo(0.00555078190408193, 15);
  });

  const PERIODS = [12, 36, 60, 120, 240, 480];
  const RATES = [0.001, 0.0025, 0.005, 0.0075, 0.01, 0.02];
  for (const type of [0, 1])
    for (const [title, first] of [
      ['a savings plan from zero', 0],
      ['a savings plan with a first deposit', 5000],
    ] as const)
      test(`${title}, type ${type}, 12 to 480 payments at 0.1 to 2 percent`, () => {
        for (const n of PERIODS)
          for (const rate of RATES) {
            const goal = Math.round(balanceOf(rate, n, 200, first, type) * 100) / 100;
            const terms = [n, -200, -first, goal, type] as const;
            const found = rateOf(terms);
            expect(Math.abs(found - rate)).toBeLessThan(1e-6);
            proves(terms, found);
            // The signs of all amounts together change nothing.
            expect(rateOf([n, 200, first, -goal, type])).toBe(found);
          }
      });

  test('loans, with and without a final balance, for both payment types', () => {
    for (const type of [0, 1])
      for (const n of PERIODS)
        for (const rate of RATES)
          for (const left of [0, 20000]) {
            const growth = (1 + rate) ** n;
            const factor = ((1 + rate * type) * (growth - 1)) / rate;
            const paid = Math.round(((100000 * growth - left) / factor) * 100) / 100;
            const terms = [n, -paid, 100000, -left, type] as const;
            const found = rateOf(terms);
            expect(Math.abs(found - rate)).toBeLessThan(1e-4);
            proves(terms, found);
          }
  });

  test('a loss has a negative rate', () => {
    for (const terms of [
      [240, -200, 0, 30000, 0],
      [240, -200, -5000, 30000, 1],
      [60, -10, 1000, 0, 0],
      [60, -10, 1000, -100, 1],
      [12, -100, 0, 101, 0],
      [3, -1, 1000, 0, 0],
    ] as const) {
      const found = rateOf(terms);
      expect(found).toBeLessThan(0);
      expect(found).toBeGreaterThan(-1);
      proves(terms, found);
    }
  });

  test('payments that equal the balance have a rate of exactly zero', () => {
    expect(num('RATE(12,-100,0,1200)')).toBe(0);
    expect(num('RATE(12,-100,-50,1250,1)')).toBe(0);
    expect(num('RATE(10,-10,100)')).toBe(0);
  });

  test('small and large rates', () => {
    for (const rate of [1e-9, 1e-7, 1e-5, 3, 40, 1e4, 1e9]) {
      const n = rate < 1 ? 360 : 6;
      const terms = [n, -100, -1000, balanceOf(rate, n, 100, 1000, 0), 0] as const;
      const found = rateOf(terms);
      expect(Math.abs(found - rate)).toBeLessThan(Math.max(1e-14, rate * 1e-13));
      proves(terms, found);
    }
    // The first payment is most of the amount: a rate of 199 for each of two periods.
    expect(num('RATE(2,-0.75,0.75375,0,1)')).toBeCloseTo(199, 9);
  });

  test('random amounts of one change of sign, for any guess above -1', () => {
    const next = sequence(270);
    const amount = () => Math.round(10 ** (1 + next() * 5) * 100) / 100;
    for (let i = 0; i < 300; i += 1) {
      const n = 2 + Math.floor(next() * 120);
      const type = next() < 0.5 ? 0 : 1;
      const paid = amount();
      const saving = next() < 0.5;
      // A saving has the last amount of another sign, and it is above the last payment. A loan has
      // the first one, above the first payment.
      const pv = saving ? -(next() < 0.3 ? 0 : amount()) : paid + amount();
      const fv = saving ? paid + amount() : -(next() < 0.3 ? 0 : amount());
      const terms = [n, -paid, pv, fv, type] as const;
      const found = rateOf(terms);
      proves(terms, found);
      for (const guess of [-0.9, 0, 0.01, 2, 50]) expect(rateOf(terms, guess)).toBe(found);
      expect(rateOf(terms, -1)).toBeNaN();
    }
  });

  test('a payment that is due with an end amount joins it', () => {
    // At time 0 the net amount is 100 - 200, so the amounts have one change of sign.
    proves([10, -200, 100, 5000, 1], num('RATE(10,-200,100,5000,1)'));
    // At time 10 it is 50 - 200.
    proves([10, -200, 1000, 50, 0], num('RATE(10,-200,1000,50)'));
    // One payment and one balance at the same time.
    expect(num('RATE(1,-10,-100,120)')).toBeCloseTo(0.1, 15);
    expect(num('RATE(1,-20,-100,132,1)')).toBeCloseTo(0.1, 15);
  });

  test('a period count that is not whole', () => {
    const value = (rate: number) => {
      const g = (1 + rate) ** 30.5;
      return -1000 * g - (200 * (g - 1)) / rate + 9000;
    };
    const found = num('RATE(30.5,-200,-1000,9000)');
    expect(value(found - 1e-12)).toBeGreaterThan(0);
    expect(value(found + 1e-12)).toBeLessThan(0);
  });

  test('amounts at both ends of the double range', () => {
    expect(num('RATE(2,-1E308,-1E308,1.75E308)')).toBeCloseTo(-0.5, 14);
    const small = [3, -1e-300, 0, 3.31e-300, 0] as const;
    expect(rateOf(small)).toBeCloseTo(0.1, 13);
  });
});

describe('RATE of other amounts', () => {
  test('no change of sign has no rate', () => {
    for (const text of [
      'RATE(240,-200,0,-100000)',
      'RATE(240,-200,-1000,0)',
      'RATE(240,-200,0,150)',
      'RATE(2,0,-48.66,0,1)',
      'RATE(10,0,0,5)',
      // The first payment is above the loan, so nothing is left to pay for.
      'RATE(10,-200,100,0,1)',
    ])
      expect([text, cf(text)]).toEqual([text, OPEN]);
  });

  test('two changes of sign: the guess selects a rate, or the call is open', () => {
    // 100 g^2 - 230 g + 132 is zero for a growth of 1.1 and of 1.2.
    expect(num('RATE(2,-230,100,362)')).toBeCloseTo(0.1, 12);
    expect(num('RATE(2,-230,100,362,0,0.5)')).toBeCloseTo(0.2, 12);
    // 100 g^2 - 100 g + 100 has no real root.
    expect(cf('RATE(2,-100,100,200)')).toBe(OPEN);
    // A loan with a deposit that comes back at the end.
    proves([36, -300, 10000, 500, 0], num('RATE(36,-300,10000,500)'));
  });

  test('a rate that rounds to -1, or is above the double range, is open', () => {
    // After the last payment, one millionth of the first one is left.
    expect(num('RATE(2,-1048576,0,1048577)')).toBeCloseTo(2 ** -20 - 1, 15);
    expect(cf('RATE(1,0,-1E30,1)')).toBe(OPEN);
    expect(cf('RATE(1,0,-1E-300,1E300)')).toBe(OPEN);
  });
});

describe('the work of an annuity', () => {
  test('a rate takes few steps, whatever the count of payments', () => {
    for (const n of [12, 480, 1e6, 1e9, 1e12, 1e15]) {
      const run = evalCf(`RATE(${n},-5,100)`);
      expect(Number.isFinite(numberOf(run))).toBe(true);
      expect([n, run.steps <= 40]).toEqual([n, true]);
    }
    expect(evalCf('RATE(480,-100,0,500000)').steps).toBeLessThan(20);
  });

  test('each evaluation is charged before it', () => {
    const { steps } = evalCf('RATE(240,-200,0,100000)');
    const run = (maxRunSteps: number) =>
      evalCf('RATE(240,-200,0,100000)', GRID, { limits: { maxRunSteps } }).text;
    expect(run(steps - 1)).toBe('limit');
    expect(run(steps)).not.toBe('limit');
  });

  test('FV and PV charge the count of bits in batches, and more only when they repeat', () => {
    const steps = (text: string) => evalCf(text).steps;
    expect(steps('FV(0.005,360,-300,20000)')).toBe(steps('FV(0.005,2,-300,20000)'));
    expect(steps('PV(0.005,360,-300,20000)')).toBe(steps('FV(0.005,2,-300,20000)'));
    // The balance is the last unit of a loan: the pair cannot hold it.
    const paid = num('PMT(0.005,360,200000)');
    const exact = steps(`FV(0.005,360,${paid},200000)`);
    expect(exact).toBeGreaterThan(steps('FV(0.005,360,-300,20000)'));
    const run = evalCf('FV(0.005,360,-300,20000)', GRID, { limits: { maxRunSteps: 5 } });
    expect(run.text).toBe('limit');
  });
});

describe('growth in pairs of doubles', () => {
  const counter = () => new RunCounter(resolveEngineLimits());

  test('the error stays below its bound', () => {
    const next = sequence(263);
    for (let i = 0; i < 400; i += 1) {
      const sign = next() < 0.3 ? -1 : 1;
      const rate = (sign * (1 + Math.floor(next() * 2 ** 20))) / 2 ** (21 + Math.floor(next() * 8));
      const n = 1 + Math.floor(next() * 700);
      if (Math.abs(n * Math.log1p(rate)) > MAX_PAIR_LOG) continue;
      const { g, scale } = fixedPoint(pairGrowth(rate, n, counter()));
      const [base, shift] = fraction(1 + rate);
      const exact = base ** BigInt(n);
      const below = 1n << BigInt(shift * n);
      const error = g * below - exact * scale;
      // The error over the exact growth, times the reciprocal of the bound.
      const bound = BigInt(Math.round(1 / GROWTH_ERROR));
      expect((error < 0n ? -error : error) * bound <= exact * scale * BigInt(n)).toBe(true);
    }
  });

  test('a balance has the same bits as the exact quotient', () => {
    const next = sequence(129);
    for (let i = 0; i < 300; i += 1) {
      const rate = (1 + Math.floor(next() * 40)) / 1024;
      const n = 2 + Math.floor(next() * 400);
      const pmt = Math.floor(next() * 2000) - 1000;
      const pv = Math.floor(next() * 200000) - 100000;
      const [base, shift] = fraction(1 + rate);
      const [r, bits] = fraction(rate);
      const grown = base ** BigInt(n);
      const unit = 1n << BigInt(shift * n);
      // -(pv g + pmt (g - 1) / r), over a common denominator, with 80 more bits.
      const top = -(BigInt(pv) * grown * r + BigInt(pmt) * (grown - unit) * (1n << BigInt(bits)));
      const quotient = (top << 80n) / (unit * r);
      const value = futureValue(rate, n, pmt, pv, 0, counter());
      const [v, s] = fraction(value);
      const difference = (quotient << BigInt(s)) - (v << 80n);
      const size = quotient < 0n ? -quotient : quotient;
      // Half a unit in the last place is at most 2^-53 of the value.
      const distance = (difference < 0n ? -difference : difference) << 53n;
      expect(distance <= (size + 2n) << BigInt(s)).toBe(true);
    }
  });
});
