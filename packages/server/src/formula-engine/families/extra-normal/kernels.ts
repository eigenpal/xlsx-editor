/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The numeric kernels of the extra normal family (server-workbook-calculation task 4.4). Each
// kernel takes checked finite inputs, counts its work on the run counter before each step, and
// gives a number, or `refused` when its loop does not settle or a shared kernel cannot compute
// the value. A refused kernel gives no guessed value.
//
// - The standard normal density, its tails and its inverse come from the normal family
//   (`normal/distribution.ts`), with the formulas of ECMA-376 Part 1, 18.17.7.229 and 18.17.7.231.
// - `gauss` is the integral of the density from 0 to z. For |z| < 2 it is density(z) × (z + z³/3 +
//   z⁵/(3·5) + …), the series of `normal/distribution.ts`, summed here without the leading 1/2,
//   so a small z keeps its relative precision: Φ(z) - 1/2 would lose it to the subtraction. For
//   |z| ≥ 2 it is 1/2 minus the small tail, which has no cancellation.
// - The densities are computed in logarithms, e^(ln φ(z) - ln σ) and e^(ln φ(z) - ln x - ln σ), so
//   a small σ or x does not overflow a product before the division.
// - `studentQuantile` is the x with two-tailed Student t probability p (the probability of
//   TINV, 18.17.7.325): I_w(k/2, 1/2) = p with w = k / (k + x²), by the bracketed search of the
//   distributions family (`distributions/inverse.ts`), which gives w and 1 - w at full precision.
import type { RunCounter } from '../../engine-limits';
import { inverseBeta } from '../distributions/inverse';
import {
  logDensity,
  MOST_SERIES_TERMS,
  normalInverse,
  normalTails,
  normalTwoTailed,
  NotConverged,
} from '../normal/distribution';

/** A kernel that cannot give a value: a loop that did not settle, or a failed shared kernel. */
export const REFUSED = 'refused' as const;
export type Kernel = number | typeof REFUSED;

/** The relative size of a last series term. */
const TOLERANCE = 2 ** -53;
/** The bound between the series and the tails, as in `normal/distribution.ts`. */
const TAIL_FROM = 2;

/** Runs a shared kernel and gives `refused` for a loop that does not settle. */
function settled(run: () => number): Kernel {
  try {
    return run();
  } catch (error) {
    if (error instanceof NotConverged) return REFUSED;
    throw error;
  }
}

/** The standard normal lower tail Φ(z). */
export const lowerTail = (z: number, counter: RunCounter): Kernel =>
  settled(() => normalTails(z, counter).lower);

/** The z with Φ(z) = p, for 0 < p < 1. */
export const inverseNormal = (p: number, counter: RunCounter): Kernel =>
  settled(() => normalInverse(p, counter));

/** The x ≥ 0 with P(|Z| > x) = alpha, for 0 < alpha < 1. */
export const twoTailedNormal = (alpha: number, counter: RunCounter): Kernel =>
  settled(() => normalTwoTailed(alpha, counter));

/** The normal density at x with mean μ and standard deviation σ > 0. */
export const normalDensity = (x: number, mean: number, sd: number): number =>
  Math.exp(logDensity((x - mean) / sd) - Math.log(sd));

/** The lognormal density at x > 0: φ((ln x - μ) / σ) / (x σ). */
export function lognormalDensity(x: number, mean: number, sd: number): number {
  const ln = Math.log(x);
  return Math.exp(logDensity((ln - mean) / sd) - ln - Math.log(sd));
}

/** z + z³/3 + z⁵/(3·5) + …, for |z| < 2; one step for each term before it is added. */
function centralSeries(z: number, counter: RunCounter): Kernel {
  const zz = z * z;
  let term = z;
  let sum = z;
  for (let n = 1; n <= MOST_SERIES_TERMS; n += 1) {
    counter.step(1);
    term *= zz / (2 * n + 1);
    sum += term;
    if (Math.abs(term) <= TOLERANCE * Math.abs(sum)) return sum;
  }
  return REFUSED;
}

/** The integral of the standard normal density from 0 to z: Φ(z) - 1/2. */
export function gauss(z: number, counter: RunCounter): Kernel {
  if (z === 0) return 0;
  if (Math.abs(z) < TAIL_FROM) {
    const sum = centralSeries(z, counter);
    return sum === REFUSED ? REFUSED : Math.exp(logDensity(z)) * sum;
  }
  return settled(() => {
    const tails = normalTails(z, counter);
    return z > 0 ? 0.5 - tails.upper : tails.lower - 0.5;
  });
}

/** The search of the distributions family: a root as [w, 1 - w], `not-converged`, or undefined. */
export type BetaSearch = typeof inverseBeta;

/**
 * The x ≥ 0 with two-tailed Student t probability p, for k ≥ 1 degrees of freedom and 0 < p < 1.
 * `search` is the bracketed search of the distributions family; a test can give another one.
 *
 * With w = k / (k + x²), I_w(k/2, 1/2) = p and x² = k (1 - w) / w. The search gives w and 1 - w,
 * each at full precision, so many degrees of freedom, where w is near 1, keep their digits.
 * It reads p itself: 1 - p loses the digits of a small p. For k = 1 the probability is
 * 1 - (2/π) arctan x, and w can fall below the least double, so x comes from the tangent.
 */
export function studentQuantile(
  k: number,
  p: number,
  counter: RunCounter,
  search: BetaSearch = inverseBeta
): Kernel {
  if (k === 1) {
    counter.step();
    return p <= 0.5 ? 1 / Math.tan((Math.PI / 2) * p) : Math.tan((Math.PI / 2) * (1 - p));
  }
  const root = search(k / 2, 0.5, p, counter);
  if (root === undefined || root === 'not-converged' || !(root[0] > 0)) return REFUSED;
  return Math.sqrt(k * root[1]) / Math.sqrt(root[0]);
}
