/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The percentage rank of PERCENTRANK (ECMA-376 Part 1, 18.17.7.249), which the extension names
// PERCENTRANK.INC and PERCENTRANK.EXC share (`../extra-ranks/percent-rank.ts`).
//
// - The rank of a number of the set is the count of numbers below it over `n - 1`, or that count
//   plus 1 over `n + 1` for the exclusive form. An x between two numbers of the set takes the
//   rank between theirs, linearly ("PERCENTRANK interpolates").
// - The rank is truncated toward zero at `significance` decimal places. The subclause names
//   "significant digits", but its examples decide: 1/15 is 0.066 and 2/15 is 0.133 at the default
//   of 3. Three significant digits of 1/15 are 0.0666 truncated, or 0.0667 rounded.
// - The rank is one exact ratio of integers until the truncation. An interpolation reads x and its
//   two neighbors by their shortest decimal text (design D3), so 1000.3 between 1000 and 1001 is
//   0.3 of the way, as 0.3 is between 0 and 1. No step rounds up and there is no tolerance: an x
//   just below a boundary keeps the rank below it.
// - The integers are bounded. A shortest text has at most 17 digits and a power of ten from -324
//   to 308, so a difference of two operands has at most 634 digits. A call reads the text of three
//   numbers at most, never of each number of the set.
import type { RunCounter } from '../../engine-limits';

/** The significance of a call that omits it (Part 1, 18.17.7.249). */
export const DEFAULT_SIGNIFICANCE = 3;

/** The most decimal places of a percentage rank: the digits of the decimal form of a double. */
export const MAX_SIGNIFICANCE = 15;

/**
 * The ratio `n / d` in [0, 1] truncated toward zero at `places` decimal places. The division is
 * exact, and the result is the double of its decimal text.
 */
export function truncatedRatio(n: bigint, d: bigint, places: number): number {
  return Number(`${(n * 10n ** BigInt(places)) / d}e-${places}`);
}

/** The shortest decimal text of a finite double, as `digits * 10 ** power`. */
function decimal(x: number): readonly [digits: bigint, power: number] {
  // With no argument, the text has as many digits as the double needs (ECMA-262,
  // Number.prototype.toExponential).
  const [mantissa, power] = x.toExponential().split('e') as [string, string];
  const [whole, rest = ''] = mantissa.split('.') as [string, string?];
  return [BigInt(whole + rest), Number(power) - rest.length];
}

/** `x - low` and `high - low` as exact integers of one decimal scale, for low < x < high. */
function fraction(x: number, low: number, high: number): readonly [part: bigint, span: bigint] {
  const parts = [decimal(x), decimal(low), decimal(high)] as const;
  const scale = Math.min(...parts.map(([, power]) => power));
  const [at, from, to] = parts.map(([digits, power]) => digits * 10n ** BigInt(power - scale)) as [
    bigint,
    bigint,
    bigint,
  ];
  return [at - from, to - from];
}

/**
 * The truncated rank of `x` in `values`, or undefined for an x below the smallest or above the
 * largest number. The caller refuses an empty set, and an inclusive set of one number, whose rank
 * divides by zero. The two passes over the numbers count on `counter` before the work.
 */
export function percentRank(
  values: readonly number[],
  x: number,
  significance: number,
  exclusive: boolean,
  counter: RunCounter
): number | undefined {
  const n = values.length;
  counter.step(2 * n);
  let below = 0;
  let equal = 0;
  let low = Number.NEGATIVE_INFINITY;
  let high = Number.POSITIVE_INFINITY;
  for (const v of values) {
    if (v < x) {
      below += 1;
      if (v > low) low = v;
    } else if (v > x) {
      if (v < high) high = v;
    } else equal += 1;
  }
  if (equal === 0 && (below === 0 || below === n)) return undefined;
  const offset = exclusive ? 1 : 0;
  const over = BigInt(exclusive ? n + 1 : n - 1);
  if (equal > 0) return truncatedRatio(BigInt(below + offset), over, significance);
  let atLow = 0;
  for (const v of values) if (v === low) atLow += 1;
  // The rank of `low` is `first / over`, and the rank of `high` is `atLow / over` above it.
  const first = BigInt(below - atLow + offset);
  const [part, span] = fraction(x, low, high);
  return truncatedRatio(first * span + BigInt(atLow) * part, over * span, significance);
}
