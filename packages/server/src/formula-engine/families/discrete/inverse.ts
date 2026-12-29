/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The inverse of the cumulative binomial distribution B(x; n, p) of ECMA-376 Part 1, 18.17.7.32:
// the smallest count x with B(x; n, p) ≥ α, as 18.17.7.64 (CRITBINOM) states it.
//
// - The walk moves away from the mean on single terms until a bound on the tail is below its
//   target. There it sums the tail, and it adds terms on the way back. No step subtracts a term
//   from a larger tail, so a small α keeps its relative precision. For α ≤ 1/2 the tail is
//   P(X ≤ x) and its target is α. Above, the tail is P(X > x) and its target is 1 − α.
// - The cumulative value is often equal to α, as B(0; 1, 0.9) = 0.1. No sum of doubles decides
//   an equality, so a tail near its target is decided apart (`reaches`). The count is enough when
//   α is at most the value that BINOMDIST gives, or at most the double nearest to the exact value.
//   The exact value reads p as its decimal (design D3 of `workbook-formulas`).
// - Below both values, a difference of at most half a unit of the 15th significant digit is not
//   definite: at 15 digits the numbers are equal, and as doubles they are not. The call is then
//   not calculated, as for a count whose two readings differ (`integer-part.ts`).
// - Each term and each term of an exact sum counts one step of the run.
import type { RunCounter } from '../../engine-limits';
import { readingsOf } from '../arithmetic/decimal';
import { decimal15 } from '../integer-part';
import { ratio } from '../reductions/binary';
import { binomialMass, binomialTails, tailSum } from './kernels';

/** The relative distance from a target within which a sum of doubles does not decide. */
const NEAR = 2 ** -40;
/** The spacing of the doubles from 1/2 to 1, which bounds the rounding of 1 − α there. */
const SPACING = 2 ** -53;
/** A walk stops when the bound on its tail is below this part of the target. */
const BELOW = 0.75;
/** Below this, a term is computed again, as it can have lost digits near the least double. */
const NORMAL = 2 ** -960;
/** The most bits of the denominator of an exact cumulative value. */
const EXACT_BITS = 8192;

/**
 * The double nearest to B(x; n, p) for the decimal p, 0 < p < 1, by integers over the
 * denominator of pⁿ. Undefined when p needs more than 15 significant digits, or when that
 * denominator has more than `EXACT_BITS` bits. It sums the shorter side.
 */
export function exactLower(
  x: number,
  n: number,
  p: number,
  counter: RunCounter
): number | undefined {
  if (decimal15(p) !== p) return undefined;
  const { coefficient, exponent } = readingsOf(p).exact;
  const places = 10n ** BigInt(-exponent);
  let [divisor, rest] = [places, coefficient];
  while (rest > 0n) [divisor, rest] = [rest, divisor % rest];
  const whole = places / divisor;
  if (n * whole.toString(2).length > EXACT_BITS) return undefined;
  const a = coefficient / divisor;
  const b = whole - a;
  const lower = x + 1 <= n - x;
  const [up, down] = lower ? [a, b] : [b, a];
  // From the end of the support: C(n, k) up^k down^(n − k), for k = 0 to the last one.
  const last = lower ? x : n - x - 1;
  let term = down ** BigInt(n);
  let sum = 0n;
  for (let k = 0; k <= last; k += 1) {
    counter.step();
    sum += term;
    term = (term * BigInt(n - k) * up) / (BigInt(k + 1) * down);
  }
  const total = whole ** BigInt(n);
  return ratio(lower ? sum : total - sum, total);
}

/**
 * The smallest integer x with B(x; n, p) ≥ α, for an integer n ≥ 0, 0 ≤ p ≤ 1 and 0 ≤ α ≤ 1, or
 * undefined when it is not definite (see the header).
 */
export function binomialInverse(
  n: number,
  p: number,
  alpha: number,
  counter: RunCounter
): number | undefined {
  if (alpha === 0 || n === 0 || p === 0) return 0;
  // P(X ≤ n − 1) = 1 − pⁿ < 1, so only n reaches α = 1.
  if (p === 1 || alpha === 1) return n;
  // The distribution of p = 1/2 is symmetric: B((n − 1)/2) is 1/2 for an odd n.
  if (p === 0.5 && alpha === 0.5) return Math.floor(n / 2);
  const q = 1 - p;
  // 1 − p of the double and of the decimal can differ. That changes a tail by at most this part.
  const decimal = p < 0.5 || decimal15(p) !== p ? q : Number((1 - p).toFixed(15));
  const near = NEAR + (n * Math.abs(decimal - q)) / q;
  const mass = (k: number) => binomialMass(k, n, p, q, counter);
  /** The ratio of the term after k to the term at k. */
  const up = (k: number) => ((n - k) * p) / ((k + 1) * q);
  /** The ratio of the term before k to the term at k. */
  const down = (k: number) => (k * q) / ((n - k + 1) * p);

  const reaches = (at: number): boolean | undefined => {
    const sum = binomialTails(at, n, p, q, counter).lower;
    if (sum >= alpha) return true;
    const value = exactLower(at, n, p, counter) ?? sum;
    if (value >= alpha) return true;
    const place = Number(value.toExponential().split('e')[1]) - 14;
    return alpha - value > 10 ** place / 2 ? false : undefined;
  };

  let x = Math.floor(n * p);
  if (alpha <= 0.5) {
    for (let term = mass(x); x >= 0; x -= 1) {
      counter.step();
      const r = down(x);
      if (r < 1 && term / (1 - r) < alpha * BELOW) break;
      term *= r;
    }
    // P(X ≤ x) is below its target. Go up to the first count that is enough.
    let sum = x < 0 ? 0 : tailSum(mass(x), x, 0, -1, down, counter);
    for (let term = 0; ;) {
      counter.step();
      term = term < NORMAL ? mass(x + 1) : term * up(x);
      x += 1;
      if (x === n) return n;
      sum += term;
      if (sum < alpha * (1 - near)) continue;
      const enough = sum > alpha * (1 + near) || reaches(x);
      if (enough !== false) return enough && x;
    }
  }
  const limit = 1 - alpha;
  const margin = limit * near + SPACING;
  if (x < n) {
    for (let term = mass(x + 1); x < n; x += 1) {
      counter.step();
      const r = up(x + 1);
      if (r < 1 && term / (1 - r) < limit * BELOW) break;
      term *= r;
    }
  }
  // P(X > x) is below its target: x is enough. Go down while the count below is enough too.
  let sum = x === n ? 0 : tailSum(mass(x + 1), x + 1, n, 1, up, counter);
  for (let term = 0; x > 0; x -= 1) {
    counter.step();
    term = term < NORMAL ? mass(x) : term * down(x + 1);
    sum += term;
    if (sum < limit - margin) continue;
    const enough = sum <= limit + margin && reaches(x - 1);
    if (enough === undefined) return undefined;
    if (!enough) return x;
  }
  return 0;
}
