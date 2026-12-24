/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// PRICE (ECMA-376 Part 1, 18.17.7.257), YIELD (18.17.7.353), DURATION (18.17.7.101), ODDFPRICE
// (18.17.7.241) and ODDFYIELD (18.17.7.242) against sums that this file writes out coupon by
// coupon, as the subclauses do. A yield on a coupon date is also proved with integers: the sum
// of the payments times a power of the growth factor is exact, so its sign shows the root.
import { describe, expect, test } from 'bun:test';
import { geometric } from '../solve';
import { evaluate, number, value } from './eval';

/** 2006-01-01, and the first of January 2, 5, 10, 30 and 50 years later. */
const START = 38718;
const ENDS = [
  [2, 39448],
  [5, 40544],
  [10, 42370],
  [30, 49675],
  [50, 56980],
] as const;

/** The value of the payments of 18.17.7.257 at a yield, less the accrued interest. */
function priceSum(
  yld: number,
  rate: number,
  redemption: number,
  f: number,
  count: number,
  toNext = 1,
  accrued = 0,
  first = 1
) {
  let sum = 0;
  // The smallest terms first.
  for (let k = count; k >= 1; k -= 1) {
    const paid = ((100 * rate) / f) * (k === 1 ? first : 1) + (k === count ? redemption : 0);
    sum += paid / Math.pow(1 + yld / f, k - 1 + toNext);
  }
  return sum - ((100 * rate) / f) * accrued;
}

const near = (got: number, want: number, relative: number) =>
  expect(Math.abs(got - want)).toBeLessThanOrEqual(relative * Math.max(1, Math.abs(want)));

/** Whether the payments are worth more than the price at a growth factor for a period, exactly. */
function worthMore(growth: number, price: number, coupon: number, redemption: number, n: number) {
  let shift = 0;
  let g = growth;
  while (!Number.isInteger(g)) {
    g *= 2;
    shift += 1;
  }
  const factor = BigInt(g);
  // price x g^n < coupon x (g^(n-1) + ... + 1) + redemption, in thousandths and 2^-(shift x n).
  let sum = -BigInt(Math.round(price * 1000));
  for (let k = 1; k <= n; k += 1) {
    const paid = BigInt(Math.round((coupon + (k === n ? redemption : 0)) * 1000));
    sum = sum * factor + (paid << BigInt(shift * k));
  }
  return sum > 0n;
}

describe('a yield against exact payments', () => {
  test('prices far below and far above the sum of the payments', () => {
    for (const [years, end] of ENDS)
      for (const f of [1, 2, 4])
        for (const rate of [0.04, 0.12])
          for (const price of [0.5, 20, 97.125, 100, 103, 250, 5000]) {
            const text = `YIELD(${START},${end},${rate},${price},100,${f},0)`;
            const found = number(text);
            const growth = 1 + found / f;
            const coupon = (100 * rate) / f;
            const check = (g: number) => worthMore(g, price, coupon, 100, years * f);
            expect([text, check(growth - 4e-15 * growth), check(growth + 4e-15 * growth)]).toEqual([
              text,
              true,
              false,
            ]);
            const total = coupon * years * f + 100;
            expect([text, Math.sign(found)]).toEqual([text, Math.sign(total - price)]);
          }
  });

  test('a price equal to the sum of the payments has a yield of exactly zero', () => {
    expect(value(`YIELD(${START},40544,0.08,140,100,2,0)`)).toBe('0');
    expect(value(`YIELD(${START},40544,0,100,100,2,0)`)).toBe('0');
  });

  test('no coupon leaves one payment, above or below its price', () => {
    near(
      number(`YIELD(${START},42370,0,80,100,2,0)`),
      2 * Math.expm1(Math.log(100 / 80) / 20),
      1e-15
    );
    near(
      number(`YIELD(${START},42370,0,125,100,2,0)`),
      2 * Math.expm1(Math.log(100 / 125) / 20),
      1e-15
    );
  });

  test('a settlement inside a coupon period, with a negative yield', () => {
    // 2025-12-09 to 2027-01-13, frequency 2, basis 0: the coupon dates are 2025-07-13, 2026-01-13
    // and so on. A = 146, DSC = 34 and E = 180 days.
    const found = number('YIELD(46000,46400,0.01,103,100,2,0)');
    expect(found).toBeLessThan(0);
    const at = (yld: number) => priceSum(yld, 0.01, 100, 2, 3, 34 / 180, 146 / 180);
    expect(at(found - 1e-13)).toBeGreaterThan(103);
    expect(at(found + 1e-13)).toBeLessThan(103);
  });

  test('a yield falls as the price rises, through zero', () => {
    let last = Infinity;
    for (let price = 80; price <= 160; price += 2.5) {
      const found = number(`YIELD(${START},42370,0.05,${price},100,2,0)`);
      expect(found).toBeLessThan(last);
      last = found;
    }
    expect(last).toBeLessThan(0);
  });

  test('a yield that rounds to -frequency is not calculated', () => {
    expect(value(`YIELD(${START},39448,0.01,1E40,100,1,0)`)).toBe('function-not-calculated YIELD');
  });

  test('a yield of one coupon period keeps its formula at simple interest', () => {
    // One period from settlement to maturity: PRICE discounts the last payment by 1 + yld / 2.
    const price = number(`PRICE(${START},38899,0.05,0.2,100,2,0)`);
    near(price, 102.5 / 1.1, 1e-14);
    near(number(`YIELD(${START},38899,0.05,${price},100,2,0)`), 0.2, 1e-13);
    // Half a period left: PRICE compounds, 18.17.7.353 does not, so the yield differs.
    const half = number('PRICE(38808,38899,0.05,0.8,100,2,0)');
    const paid = half / 100 + 0.0125;
    near(number(`YIELD(38808,38899,0.05,${half},100,2,0)`), ((1.025 - paid) / paid) * 4, 1e-13);
    expect(number(`YIELD(38808,38899,0.05,${half},100,2,0)`)).not.toBeCloseTo(0.8, 2);
  });
});

describe('a price and a duration against their sums', () => {
  test('PRICE', () => {
    for (const [years, end] of ENDS)
      for (const f of [1, 2, 4])
        for (const yld of [0, 1e-12, 1e-6, 0.001, 0.05, 0.9, 7])
          near(
            number(`PRICE(${START},${end},0.06,${yld},100,${f},0)`),
            priceSum(yld, 0.06, 100, f, years * f),
            4e-14
          );
  });

  test('DURATION', () => {
    for (const [years, end] of ENDS)
      for (const f of [1, 2, 4])
        for (const yld of [0, 1e-12, 1e-9, 1e-6, 1e-4, 0.01, 0.05, 0.4, 7]) {
          let total = 0;
          let weighted = 0;
          for (let k = years * f; k >= 1; k -= 1) {
            const paid = (6 / f + (k === years * f ? 100 : 0)) / Math.pow(1 + yld / f, k);
            total += paid;
            weighted += k * paid;
          }
          near(number(`DURATION(${START},${end},0.06,${yld},${f},0)`), weighted / total / f, 4e-14);
        }
  });

  test('the mean of a geometric series, across the change of its two forms', () => {
    for (const n of [1, 2, 3, 7, 60, 480])
      for (const x of [0, 1e-14, 1e-8, 1e-4, 0.01, 0.3, 0.4999, 0.5001, 2, 30]) {
        let sum = 0;
        let weighted = 0;
        for (let j = n - 1; j >= 0; j -= 1) {
          sum += Math.exp(-j * x);
          weighted += j * Math.exp(-j * x);
        }
        const got = geometric(n, x);
        near(got.sum, sum, 2e-14);
        near(got.mean, weighted / sum, 2e-13);
      }
  });
});

describe('an odd short first period', () => {
  // Settlement 2006-02-01, issue 2006-01-01, first coupon 2006-07-01, maturity 2010-01-01,
  // frequency 2, basis 1: A = 31, DFC = 181, DSC = 150 and E = 181 days, with 8 coupons.
  const terms = '38749,40179,38718,38899,0.08';
  const at = (yld: number) => priceSum(yld, 0.08, 100, 2, 8, 150 / 181, 31 / 181, 1);

  test('ODDFPRICE is the sum of 18.17.7.241', () => {
    for (const yld of [0, 1e-9, 0.09, 3])
      near(number(`ODDFPRICE(${terms},${yld},100,2,1)`), at(yld), 2e-14);
  });

  test('ODDFPRICE pays a part of the first coupon after a later issue date', () => {
    // Issue 2006-01-16: A = 16 and DFC = 166 days of the same period of 181.
    near(
      number('ODDFPRICE(38749,40179,38733,38899,0.08,0.09,100,2,1)'),
      priceSum(0.09, 0.08, 100, 2, 8, 150 / 181, 16 / 181, 166 / 181),
      2e-14
    );
  });

  test('ODDFYIELD finds positive and negative yields', () => {
    for (const price of [5, 97, 125, 140, 400]) {
      const found = number(`ODDFYIELD(${terms},${price},100,2,1)`);
      expect(at(found - 1e-12)).toBeGreaterThan(price);
      expect(at(found + 1e-12)).toBeLessThan(price);
      expect(Math.sign(found)).toBe(Math.sign(at(0) - price));
    }
  });

  test('ODDFYIELD without a payment to discount is not calculated', () => {
    expect(value('ODDFYIELD(38749,40179,38718,38899,0,0,100,2,1)')).toBe(
      'function-not-calculated ODDFYIELD'
    );
    expect(value(`ODDFYIELD(${terms},97,0,2,1)`)).toBe('function-not-calculated ODDFYIELD');
  });

  test('the work of an odd yield does not depend on the count of coupons', () => {
    const steps = (maturity: number) =>
      evaluate(`ODDFYIELD(38749,${maturity},38718,38899,0.08,97,100,2,1)`).steps;
    expect(steps(2958101) - steps(40179)).toBeLessThan(10);
  });
});

describe('a term that a 30/360 basis counts as no day', () => {
  // 2024-03-30 to 2024-03-31. The formula of each subclause divides by that count.
  const days = '45381,45382';
  const calls = (basis: number): readonly (readonly [string, string])[] => [
    ['DISC', `DISC(${days},99,100,${basis})`],
    ['INTRATE', `INTRATE(${days},99,100,${basis})`],
    ['YIELDDISC', `YIELDDISC(${days},99,100,${basis})`],
    ['YIELDMAT', `YIELDMAT(${days},45000,0.05,99,${basis})`],
    ['YIELD', `YIELD(${days},0.05,100,100,2,${basis})`],
    ['ODDLYIELD', `ODDLYIELD(${days},45350,0.05,99,100,2,${basis})`],
  ];
  test('a rate for that term is not calculated', () => {
    for (const basis of [0, 4])
      for (const [name, text] of calls(basis))
        expect([text, value(text)]).toEqual([text, `function-not-calculated ${name}`]);
  });

  test('a basis that counts the actual day gives the rate', () => {
    for (const [, text] of calls(3)) expect([text, number(text) > 0]).toEqual([text, true]);
    near(number(`DISC(${days},99,100,3)`), 0.01 * 365, 1e-14);
  });

  test('a price needs no division by the count', () => {
    expect(number(`PRICEDISC(${days},0.05,100,0)`)).toBe(100);
  });
});
