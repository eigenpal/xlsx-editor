/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Payment lists and bonds next to unrelated totals: ECMA-376 Part 1, 18.17.7.349 (XIRR),
// 18.17.7.353 (YIELD), 18.17.7.257 (PRICE) and 18.17.7.173 (IRR).
import { test } from 'bun:test';
import { inputs, isolate } from './expensive-inputs';
import { c } from './writer-functions';

const DAY = 40_000;
const list = (count: number, formula: (i: number) => string) =>
  Array.from({ length: count }, (_, i) => formula(i));
/** One payment out, then equal payments on the next days. The sum of the payments is positive. */
const outlay = (count: number) => -(count - 1) * 9;
const flows = (count: number) =>
  inputs(count, (i) => [c('A' + i, i === 1 ? outlay(count) : 10), c('B' + i, DAY + i)]);
/** Whether `rate` gives the payments a present value of zero, to a small part of the outlay. */
function solves(count: number, rate: number, days: number) {
  let sum = 0;
  for (let i = count; i > 1; i--) sum += 10 * (1 + rate) ** (-(i - 1) / days);
  return Math.abs(sum + outlay(count)) <= 1e-6 * -outlay(count);
}
const xirr = (count: number) => `XIRR(Inputs!A1:A${count},Inputs!B1:B${count})`;

for (const count of [3000, 10_000])
  test(`XIRR over ${count} rows keeps the unrelated totals`, () => {
    isolate({
      data: flows(count),
      formulas: [xirr(count)],
      value: () => (rate) => solves(count, rate, 365),
    });
  }, 60_000);

test('fifty XIRR calls over 200 rows keep the unrelated totals', () => {
  isolate(
    {
      data: flows(200),
      formulas: list(50, () => xirr(200)),
      value: () => (rate) => solves(200, rate, 365),
    },
    10
  );
}, 60_000);

test('1,000 YIELD calls on bonds of 30 years keep the unrelated totals', () => {
  // At a price equal to the redemption value the yield is the coupon rate.
  isolate(
    {
      data: flows(3),
      formulas: list(1000, (i) => `YIELD(42005,52963,${(300 + i) / 10_000},100,100,2,0)`),
      value: (i) => (rate) => Math.abs(rate - (300 + i) / 10_000) <= 1e-9,
    },
    200
  );
}, 60_000);

test('a bond that matures in the last year keeps the unrelated totals', () => {
  isolate({
    data: flows(3),
    formulas: ['YIELD(42005,2958465,0.05,100,100,4,0)'],
    value: () => (rate) => Math.abs(rate - 0.05) <= 1e-4,
  });
}, 60_000);

test('IRR over 20,000 payments keeps the unrelated totals', () => {
  isolate({
    data: flows(20_000),
    formulas: ['IRR(Inputs!A1:A20000)'],
    value: () => (rate) => solves(20_000, rate, 1),
    reason: 'function-not-calculated',
  });
}, 60_000);
