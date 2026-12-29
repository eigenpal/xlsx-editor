/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The standard normal distribution for the normal family (server-workbook-calculation task 4.4):
// the density of 18.17.7.231, its integral from negative infinity (the cumulative distribution of
// 18.17.7.229 with cumulative-flag TRUE), and the inverse of that integral (18.17.7.232).
//
// - Density: e^(-z²/2) / √(2π). The square of z is split into an exact part and a small part, so
//   the exponent keeps its precision for a large z, and the logarithm of the density is exact
//   to the rounding of its terms, with no underflow.
// - Integral, |z| < 2: 1/2 + density(z) × (z + z³/3 + z⁵/(3·5) + …). Each term of the series is
//   positive for z > 0, so the sum has no cancellation. At z = -2 the half and the product cancel
//   to about 0.02, which keeps an error near 10^-14 relative.
// - Integral, |z| ≥ 2: the upper tail is density(z) / (z + 1/(z + 2/(z + 3/(z + …)))), a continued
//   fraction that converges for every z > 0 and faster as z grows. It is evaluated from the front
//   (each step multiplies the value by a ratio), and in logarithms, so a tail below the double
//   range has an exact logarithm.
// - Inverse: the x ≥ 0 with a given two-tailed probability alpha. The logarithm of the tail is
//   concave and falls as x grows. Newton steps on it, from x0 = √(-2 ln alpha), where the bound
//   tail(x) ≤ e^(-x²/2) / 2 gives tail(x0) ≤ alpha / 2, fall to the root without passing it. For
//   alpha ≥ 1/2 the steps solve for the integral from 0 to x, which keeps an alpha near 1. The
//   inverse at p is -x for alpha = 2p below 1/2, and x for alpha = 2(1 - p) above it.
//
// Every term of a series, every step of a continued fraction, and every Newton step counts one
// step on the run counter before it is taken, and each loop has a fixed most count. A loop that
// does not meet its tolerance within that count is a value that cannot be computed: #N/A
// (18.17.7.230, 18.17.7.232), never a guess.
import type { RunCounter } from '../../engine-limits';

/** ln √(2π). */
const LN_SQRT_2PI = 0.5 * Math.log(2 * Math.PI);
/** The split of z for its square: 12 bits after the binary point. */
const SPLIT = 2 ** 12;
/** Below this, the square of the split part of z is exact in a double. */
const SPLIT_LIMIT = 2 ** 20;
/** The most terms of the series. At |z| = 2 it meets its tolerance in about 30. */
export const MOST_SERIES_TERMS = 100;
/** The most steps of the continued fraction. At z = 2 it meets its tolerance in about 300. */
export const MOST_FRACTION_STEPS = 2000;
/** The most Newton steps of the inverse. From the start bound it takes fewer than 10. */
export const MOST_NEWTON_STEPS = 64;
/** The relative tolerance of a series term, a fraction step, and a Newton step. */
const TOLERANCE = 2 ** -53;
/** The bound between the series and the continued fraction. */
const TAIL_FROM = 2;

/** A loop that did not meet its tolerance within its most count. */
export class NotConverged {
  readonly kind = 'not-converged';
}

/** -z²/2, with the square of z split so that its first part is exact. */
function halfSquare(z: number): number {
  const a = Math.abs(z);
  if (!(a < SPLIT_LIMIT)) return -0.5 * a * a;
  const hi = Math.round(a * SPLIT) / SPLIT;
  const lo = a - hi;
  return -0.5 * hi * hi - lo * (hi + 0.5 * lo);
}

/** The logarithm of the standard normal density at z. */
export function logDensity(z: number): number {
  return halfSquare(z) - LN_SQRT_2PI;
}

/** The standard normal density at z (18.17.7.231). */
export function density(z: number): number {
  return Math.exp(logDensity(z));
}

/** z + z³/3 + z⁵/(3·5) + …, for |z| < 2; one step for each term. */
function series(z: number, counter: RunCounter): number {
  const zz = z * z;
  let term = z;
  let sum = z;
  for (let n = 1; n <= MOST_SERIES_TERMS; n += 1) {
    counter.step(1);
    term *= zz / (2 * n + 1);
    sum += term;
    if (Math.abs(term) <= TOLERANCE * Math.abs(sum)) return sum;
  }
  throw new NotConverged();
}

/**
 * The logarithm of z + 1/(z + 2/(z + 3/(z + …))) for z ≥ 2, from the front: the value after n
 * steps is the value before times C×D (the modified method of Lentz). One step for each.
 */
function logFraction(z: number, counter: RunCounter): number {
  if (z === Number.POSITIVE_INFINITY) return Number.POSITIVE_INFINITY;
  const tiny = 1e-300;
  let log = Math.log(z);
  let c = z;
  let d = 0;
  for (let n = 1; n <= MOST_FRACTION_STEPS; n += 1) {
    counter.step(1);
    d = z + n * d;
    if (d === 0) d = tiny;
    c = z + n / c;
    if (c === 0) c = tiny;
    d = 1 / d;
    const delta = c * d;
    log += Math.log(delta);
    if (Math.abs(delta - 1) <= TOLERANCE) return log;
  }
  throw new NotConverged();
}

/** The logarithm of the upper tail, the integral from z to infinity, for z ≥ 2. */
function logUpperTail(z: number, counter: RunCounter): number {
  return logDensity(z) - logFraction(z, counter);
}

/**
 * The integral of the density from negative infinity to z, and from z to infinity. Each is
 * computed where it is small, so neither loses its relative precision to a subtraction from 1,
 * other than near z = -2 and z = 2 (see the header).
 */
export function normalTails(z: number, counter: RunCounter): { lower: number; upper: number } {
  if (Number.isNaN(z)) throw new RangeError('normalTails: z is not a number');
  if (Math.abs(z) < TAIL_FROM) {
    const lower = 0.5 + density(z) * series(z, counter);
    return { lower, upper: 1 - lower };
  }
  const small = Math.exp(logUpperTail(Math.abs(z), counter));
  return z > 0 ? { lower: 1 - small, upper: small } : { lower: small, upper: 1 - small };
}

/** The standard normal cumulative distribution at z (18.17.7.231 integrated). */
export function normalLower(z: number, counter: RunCounter): number {
  return normalTails(z, counter).lower;
}

/** The logarithm of the upper tail for x ≥ 0; one step for each term or fraction step. */
function logTail(x: number, counter: RunCounter): number {
  if (x < TAIL_FROM) return Math.log(0.5 - density(x) * series(x, counter));
  return logUpperTail(x, counter);
}

/**
 * The x ≥ 0 with density(x) × series(x) = c, for 0 < c ≤ 1/4: the integral from 0 to x. It is
 * concave, and at most x / √(2π), so Newton steps from c√(2π) rise to the root without passing it.
 */
function centralPoint(c: number, counter: RunCounter): number {
  let x = c * Math.sqrt(2 * Math.PI);
  for (let n = 1; n <= MOST_NEWTON_STEPS; n += 1) {
    counter.step(1);
    const step = c / density(x) - series(x, counter);
    if (!(step > TOLERANCE * 4 * x)) return step > 0 ? x + step : x;
    x += step;
  }
  throw new NotConverged();
}

/**
 * The x ≥ 0 with P(|Z| > x) = alpha for a standard normal Z and 0 < alpha ≤ 1: the upper tail at
 * x is alpha / 2. Newton steps on the logarithm of the tail, from above the root. An alpha near 0
 * keeps its precision, which 1 - alpha / 2 loses, and so does an alpha near 1. Throws
 * `NotConverged` when the steps do not settle.
 */
export function normalTwoTailed(alpha: number, counter: RunCounter): number {
  if (!(alpha > 0 && alpha <= 1)) throw new RangeError('normalTwoTailed: alpha is outside (0, 1]');
  if (alpha === 1) return 0;
  // 1 - alpha is exact here.
  if (alpha >= 0.5) return centralPoint((1 - alpha) / 2, counter);
  // The half of the least double is 0: its logarithm is not.
  const target = Math.log(alpha) - Math.LN2;
  // tail(x) ≤ e^(-x²/2) / 2, so tail(x0) ≤ alpha / 2: x0 is at or above the root.
  let x = Math.sqrt(-2 * Math.log(alpha));
  for (let n = 1; n <= MOST_NEWTON_STEPS; n += 1) {
    counter.step(1);
    const log = logTail(x, counter);
    // g(x) = log - target and g'(x) = -density(x) / tail(x).
    const step = (log - target) * Math.exp(log - logDensity(x));
    if (!Number.isFinite(step)) throw new NotConverged();
    // From above the root each step is 0 or negative; a positive one is rounding at the root.
    if (step >= 0 || -step <= TOLERANCE * 4 * x) return step < 0 ? x + step : x;
    x += step;
  }
  throw new NotConverged();
}

/** The z with normalLower(z) = p, for 0 < p < 1 (18.17.7.232). */
export function normalInverse(p: number, counter: RunCounter): number {
  if (!(p > 0 && p < 1)) throw new RangeError('normalInverse: p is outside (0, 1)');
  // 1 - p is exact for p ≥ 1/2, and so is each double of a probability.
  if (p >= 0.5) return normalTwoTailed(2 * (1 - p), counter);
  return -normalTwoTailed(2 * p, counter);
}
