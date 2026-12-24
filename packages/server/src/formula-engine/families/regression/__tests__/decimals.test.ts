/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The counts that a decimal decides, against integer arithmetic: the points that TRIMMEAN
// excludes (ECMA-376 Part 1, 18.17.7.330), the integers of PERMUT (18.17.7.250), and the total of
// the probabilities of PROB (18.17.7.260).
import { describe, expect, test } from 'bun:test';
import { addToOne, excludedFromEachEnd, integerPart } from '../decimals';

describe('the points that TRIMMEAN excludes', () => {
  test('each whole percent of 4 to 500 points gives the count of integer arithmetic', () => {
    const wrong: string[] = [];
    for (let percent = 0; percent < 100; percent += 1)
      for (let n = 4; n <= 500; n += 1) {
        // n * percent / 100, rounded down to a multiple of 2, and half of it.
        const want = Math.floor((n * percent) / 200);
        const got = excludedFromEachEnd(n, percent / 100);
        if (got !== want) wrong.push(`${percent}% of ${n}: ${got}, not ${want}`);
      }
    expect(wrong).toEqual([]);
  });

  test('a calculated percent gives the right count, or none', () => {
    let refused = 0;
    let calculated = 0;
    const wrong: string[] = [];
    const take = (n: number, percent: number, want: number, text: string) => {
      const got = excludedFromEachEnd(n, percent);
      if (got === undefined) refused += 1;
      else if (got === want) calculated += 1;
      else wrong.push(`${text} of ${n}: ${got}, not ${want}`);
    };
    for (let k = 1; k < 100; k += 1)
      for (let n = 4; n <= 200; n += 1) {
        take(n, 1 - (100 - k) / 100, Math.floor((n * k) / 200), `1-${100 - k}%`);
        if (k < n) take(n, k / n, Math.floor(k / 2), `${k}/${n}`);
      }
    expect(wrong).toEqual([]);
    // A share k/n of an odd k is away from a multiple of 2, so its rounding decides nothing.
    expect(excludedFromEachEnd(7, 3 / 7)).toBe(1);
    expect(excludedFromEachEnd(7, 2 / 7)).toBeUndefined();
    expect(calculated).toBeGreaterThan(5 * refused);
  });

  test('the ends of the range', () => {
    expect(excludedFromEachEnd(10, 0)).toBe(0);
    expect(excludedFromEachEnd(10, Number.MIN_VALUE)).toBe(0);
    expect(excludedFromEachEnd(10, 0.999999999999999)).toBe(4);
    // At 15 digits the percent is 1, which is outside the range of 18.17.7.330.
    expect(excludedFromEachEnd(10, 0.9999999999999999)).toBeUndefined();
  });
});

describe('the integer part of a number', () => {
  test('a product of two-decimal amounts gives the integer of the exact product, or none', () => {
    let refused = 0;
    for (let cents = 1; cents <= 20_000; cents += 1) {
      const got = integerPart((cents / 100) * 100);
      if (got === undefined) refused += 1;
      else expect(got).toBe(cents);
    }
    expect(refused).toBeGreaterThan(0);
    expect(integerPart(4.35 * 100)).toBeUndefined();
    expect(integerPart(434.99)).toBe(434);
    expect(integerPart(1e300)).toBe(1e300);
  });
});

describe('probabilities that add to 1', () => {
  /** Positive integers that add to `total`, by a fixed pseudo-random sequence. */
  function parts(total: number, count: number, seed: number): number[] {
    let state = seed;
    const cuts = new Set<number>();
    while (cuts.size < count - 1) {
      state = (state * 48271) % 2147483647;
      cuts.add(1 + (state % (total - 1)));
    }
    const ends = [0, ...[...cuts].sort((a, b) => a - b), total];
    return ends.slice(1).map((end, i) => end - ends[i]!);
  }

  test('each set of counts over a total, and each set of decimals, adds to 1', () => {
    for (let i = 1; i <= 4000; i += 1) {
      const count = 2 + (i % 40);
      for (const total of [100, 10_000, 50 + ((i * 97) % 3000)])
        expect(addToOne(parts(total, count, i).map((part) => part / total))).toBe('yes');
    }
  });

  test('one unit of difference is not 1, down to the 14th decimal', () => {
    for (const digits of [2, 6, 10, 14]) {
      const unit = 10 ** -digits;
      expect(addToOne([0.35, 0.57, 0.08 + unit])).toBe('no');
      expect(addToOne([0.35, 0.57, 0.08 - unit])).toBe('no');
    }
    expect(addToOne([0.5, 0.500000000000002])).toBe('unclear');
    expect(addToOne([0.5, 0.25])).toBe('no');
    expect(addToOne([1, Number.MIN_VALUE])).toBe('yes');
  });
});
