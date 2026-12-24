/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The growth (1 + rate)^n of the annuity relation (ECMA-376 Part 1, 18.17.7.263) for a whole n, in
// pairs of doubles. A pair is the unevaluated sum of a double and its rounding error, so it
// holds about 106 bits. An operation on pairs takes about twenty operations on doubles, where the
// wide integers of `balance.ts` need products of hundreds of bits.
//
// The error of the growth has a proven bound (`GROWTH_ERROR`). The caller uses a result only when
// that bound leaves its rounding safe, else it repeats the call with the wide integers.
import type { RunCounter } from '../../engine-limits';

/** A pair of doubles: the value is the sum, and the second is at most half a unit of the first. */
export type Pair = readonly [number, number];

/** 2^27 + 1, which splits a double into two halves of 26 bits. */
const SPLIT = 134217729;

/** The product of two pairs. The factors stay between 2^-900 and 2^900 (`MAX_PAIR_LOG`). */
function times(a: Pair, b: Pair): Pair {
  const p = a[0] * b[0];
  const s = SPLIT * a[0];
  const ah = s - (s - a[0]);
  const al = a[0] - ah;
  const t = SPLIT * b[0];
  const bh = t - (t - b[0]);
  const bl = b[0] - bh;
  const lost = al * bl - (p - ah * bh - al * bh - ah * bl);
  const rest = lost + (a[0] * b[1] + a[1] * b[0]);
  const sum = p + rest;
  return [sum, rest - (sum - p)];
}

/** The largest |n log(1 + rate)| of `pairGrowth`: a product and its error stay normal numbers. */
export const MAX_PAIR_LOG = 600;

/**
 * The relative error of `pairGrowth` for each period. A product of pairs has a relative error below
 * 2^-102. Squaring doubles the error of its factor and adds one more, so the error of a power
 * stays below twice its exponent times that bound.
 */
export const GROWTH_ERROR = 2 ** -101;

/** The multiplications of pairs that one step of the run covers. */
const PAIR_BATCH = 32;

/**
 * (1 + rate)^n for a whole n from 1 to 2^53, with |n log(1 + rate)| of at most `MAX_PAIR_LOG`. Each
 * bit of n takes at most two multiplications, so a file cannot make the loop long. The steps are
 * counted first.
 */
export function pairGrowth(rate: number, n: number, counter: RunCounter): Pair {
  const bits = Math.floor(Math.log2(n)) + 1;
  counter.step(Math.ceil((2 * bits) / PAIR_BATCH));
  // 1 + rate is exact as a pair.
  const sum = 1 + rate;
  const back = sum - 1;
  let power: Pair = [sum, 1 - (sum - back) + (rate - back)];
  let growth: Pair = [1, 0];
  let rest = n;
  while (rest > 0) {
    if (rest % 2) growth = times(growth, power);
    rest = Math.floor(rest / 2);
    if (rest) power = times(power, power);
  }
  return growth;
}

/** The bits of a growth that its integer form keeps, far past the bits of a pair. */
const KEPT = 140;

/**
 * A growth of `pairGrowth` as the integer `g` over the power of two `scale`. The first double of the
 * pair is exact there. The second one loses less than 2^-140 of the growth, which the bound of
 * its error covers.
 */
export function fixedPoint([high, low]: Pair): { g: bigint; scale: bigint } {
  const shift = Math.max(0, KEPT - Math.floor(Math.log2(high)));
  const factor = 2 ** shift;
  return {
    g: BigInt(high * factor) + BigInt(Math.trunc(low * factor)),
    scale: 1n << BigInt(shift),
  };
}
