/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// CRITBINOM (ECMA-376 Part 1, 18.17.7.64): the smallest count whose cumulative binomial value
// (18.17.7.32) is greater than or equal to alpha. Each expected count comes from integers: the
// cumulative values are sums of C(n, k) a^k (m - a)^(n - k) over m^n for p = a/m.
import { describe, expect, test } from 'bun:test';
import { calc, value } from './harness';

/** The numerators of the cumulative values over m^n, for the counts 0 to n. */
function cumulative(n: number, a: bigint, m: bigint): bigint[] {
  const out: bigint[] = [];
  let binomial = 1n;
  let sum = 0n;
  for (let k = 0; k <= n; k += 1) {
    sum += binomial * a ** BigInt(k) * (m - a) ** BigInt(n - k);
    out.push(sum);
    binomial = (binomial * BigInt(n - k)) / BigInt(k + 1);
  }
  return out;
}

describe('an alpha equal to a cumulative value', () => {
  test('its exact decimal selects that count, for each multiple of 5 percent', () => {
    const wrong: string[] = [];
    for (let n = 1; n <= 9; n += 1)
      for (let i = 1; i < 20; i += 1) {
        const sums = cumulative(n, BigInt(i), 20n);
        for (let x = 0; x < n; x += 1) {
          // 20^n divides 10^(2n), so 2n decimals hold the value exactly.
          const digits = String(sums[x]! * 5n ** BigInt(n)).padStart(2 * n, '0');
          const got = value(`CRITBINOM(${n},${i / 20},0.${digits})`);
          if (got !== String(x)) wrong.push(`${n},${i / 20},0.${digits}: ${got}, not ${x}`);
        }
      }
    expect(wrong).toEqual([]);
  });

  test('the value that BINOMDIST gives selects its count', () => {
    const wrong: string[] = [];
    for (const n of [1, 2, 5, 16, 40, 100, 365, 1000])
      for (const p of ['0.05', '0.123', '0.3', '0.7', '0.9', '0.99999'])
        for (const z of [-3, -1, 0, 1, 3]) {
          const mean = n * Number(p);
          const x = Math.round(mean + z * Math.sqrt(mean * (1 - Number(p))));
          if (x < 0 || x >= n) continue;
          const got = value(`CRITBINOM(${n},${p},BINOMDIST(${x},${n},${p},TRUE))`);
          if (got !== String(x)) wrong.push(`${n},${p},${x}: ${got}`);
        }
    expect(wrong).toEqual([]);
  });

  test('the median of an odd number of trials of 1/2, also for many trials', () => {
    for (const n of [1, 7, 101, 1_000_001, 1e15 + 1])
      expect(value(`CRITBINOM(${n},0.5,0.5)`)).toBe(String((n - 1) / 2));
  });
});

describe('an alpha between two cumulative values', () => {
  test('a decimal next to a cumulative value takes the next count', () => {
    expect(value('CRITBINOM(1,0.9,0.1)')).toBe('0');
    expect(value('CRITBINOM(1,0.9,0.10000000000001)')).toBe('1');
    expect(value('CRITBINOM(1,0.9,0.09999999999999)')).toBe('0');
    expect(value('CRITBINOM(2,0.1,0.81)')).toBe('0');
    expect(value('CRITBINOM(2,0.1,0.81000000000001)')).toBe('1');
  });

  test('an alpha that is above only past the 15th digit is not calculated', () => {
    // B(0; 2, 1/2) is 1/4 exactly. The alpha is equal to it at 15 digits, and not as a double.
    expect(value('CRITBINOM(2,0.5,0.2500000000000001)')).toBe('function-not-calculated CRITBINOM');
    expect(value('CRITBINOM(2,0.5,0.25000000000001)')).toBe('1');
    // 1-0.7 is 0.30000000000000004, and BINOMDIST gives that number for B(0; 1, 0.7).
    expect(value('CRITBINOM(1,0.7,1-0.7)')).toBe('0');
    expect(value('CRITBINOM(1,0.7,0.3)')).toBe('0');
  });
});

describe('an alpha in a far tail', () => {
  test('no digit is lost to a subtraction from a larger tail', () => {
    for (const [args, want] of [
      ['1000,0.5,1E-18', 362],
      ['1000,0.5,1E-30', 321],
      ['1000,0.5,0.9999999999999', 616],
      ['1000000,0.3,1E-20', 295761],
    ] as const)
      expect([args, value(`CRITBINOM(${args})`)]).toEqual([args, String(want)]);
  });

  test('the count agrees with integers for each power of ten', () => {
    const [n, a, m] = [200, 3n, 10n];
    const sums = cumulative(n, a, m);
    const whole = m ** BigInt(n);
    for (let e = 1; e <= 30; e += 1) {
      const scale = 10n ** BigInt(e);
      const low = sums.findIndex((s) => s * scale >= whole);
      expect([e, value(`CRITBINOM(200,0.3,1E-${e})`)]).toEqual([e, String(low)]);
      if (e > 14) continue;
      const high = sums.findIndex((s) => (whole - s) * scale <= whole);
      expect([e, value(`CRITBINOM(200,0.3,0.${'9'.repeat(e)})`)]).toEqual([e, String(high)]);
    }
  });

  test('the work stays near the size of the distribution', () => {
    // The standard deviation is 458: the walk is about 9 of them, and the tail is short there.
    expect(calc('CRITBINOM(1000000,0.3,1E-20)').steps).toBeLessThan(8000);
    expect(calc('CRITBINOM(1000,0.5,1E-30)').steps).toBeLessThan(400);
  });
});
