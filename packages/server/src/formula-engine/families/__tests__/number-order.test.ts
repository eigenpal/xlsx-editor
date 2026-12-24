/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The two orders of two numbers: as doubles (ECMA-376 Part 1, 18.17.5.2), and as decimals of 15
// significant digits, which the committed case `Doubles!A2` of `fixtures/calculated.json` holds.
import { expect, test } from 'bun:test';
import { undecidedOrder } from '../number-order';

test('a calculated decimal and the decimal that it stands for have two orders', () => {
  for (const [a, b] of [
    [0.1 + 0.2, 0.3],
    [0.7 - 0.4, 0.3],
    [4.35 * 100, 435],
    [-(0.1 + 0.2), -0.3],
    // Integers of 16 digits that are one apart.
    [1234567890123456, 1234567890123457],
  ] as const) {
    expect([a, b, undecidedOrder(a, b)]).toEqual([a, b, true]);
    expect([b, a, undecidedOrder(b, a)]).toEqual([b, a, true]);
  }
});

test('equal numbers, and numbers that differ within 15 digits, have one order', () => {
  for (const [a, b] of [
    [0.3, 0.3],
    [0, -0],
    [0.3, 0.300000000000001],
    [123456789012345, 123456789012346],
    [0.1 + 0.2, -0.3],
    // The rest of a subtraction is not zero in either reading.
    [0.1 + 0.2 - 0.3, 0],
    [Number.MIN_VALUE, 0],
    [Number.MIN_VALUE, 2 * Number.MIN_VALUE],
    [Number.MAX_VALUE, -Number.MAX_VALUE],
  ] as const)
    expect([a, b, undecidedOrder(a, b)]).toEqual([a, b, false]);
});

test('the check of the distance never hides two orders', () => {
  // A fixed-seed generator (mulberry32).
  let seed = 20250101;
  const random = () => {
    seed = (seed + 0x6d2b79f5) | 0;
    let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
  let open = 0;
  for (let i = 0; i < 20_000; i += 1) {
    const a = (1 + 9 * random()) * 10 ** Math.floor(random() * 600 - 300);
    // From one unit of the last place to well past the 15th digit.
    const b = a * (1 + (random() - 0.5) * 10 ** -(12 + 4 * random()));
    const want = a !== b && Number(a.toPrecision(15)) === Number(b.toPrecision(15));
    if (undecidedOrder(a, b) !== want) throw new Error(`${a} ${b}`);
    if (want) open += 1;
  }
  expect(open).toBeGreaterThan(1000);
});
