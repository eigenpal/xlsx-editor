/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The sums of masses of the extra discrete family (server-workbook-calculation task 4.4): a sum
// of neighbouring terms of a binomial or a hypergeometric distribution, and the hypergeometric
// mass of HYPGEOMDIST (ECMA-376 Part 1, 18.17.7.146).
//
// - The binomial and the hypergeometric masses are log-concave in the count: the ratio of the
//   term after k to the term at k falls as k grows, and it crosses 1 at the mode. So a sum over
//   a range starts at the term of the range next to the mode, and walks out in each direction,
//   each term the last one times a ratio. Every term of a walk is smaller than the last one.
// - A walk stops at the end of the range, at a term of 0, or when the rest of its side, at most
//   term * r / (1 - r) for the last ratio r, is below 2^-54 of the sum, as the cumulative sums of
//   the discrete family stop (`discrete/kernels.ts`). A ratio of 1 or more never stops a walk
//   early, so a mode that rounding moves by one only adds terms.
// - Each term counts one step of the run before it is added, so a range whose terms near the
//   mode are more than the step cap allows reaches the cap. A walk counts in steps of one: a
//   caller gives no count above 2^53 - 1.
import type { RunCounter } from '../../engine-limits';
import { binomialMass, exactCombin } from '../discrete/kernels';

/** A sum stops when the rest of a side is below this part of the sum. */
const NEGLIGIBLE = 2 ** -54;

/** One distribution over the integers: its mass and the ratio of neighbouring masses. */
export interface Terms {
  /** The mass at the integer k. */
  mass(k: number): number;
  /** The mass at k + 1 divided by the mass at k, for k in the support below its end. */
  up(k: number): number;
  /** The integer where the ratio `up` crosses 1, or near it. */
  readonly mode: number;
}

/** The sum of the masses at the integers from `low` to `high`, low <= high. */
export function rangeSum(terms: Terms, low: number, high: number, counter: RunCounter): number {
  const start = Math.min(Math.max(terms.mode, low), high);
  counter.step();
  const first = terms.mass(start);
  let sum = first;
  // Up from the start.
  let t = first;
  for (let k = start; k < high && t > 0; k += 1) {
    counter.step();
    const r = terms.up(k);
    t *= r;
    sum += t;
    if (r < 1 && (t * r) / (1 - r) <= sum * NEGLIGIBLE) break;
  }
  // Down from the start: the ratio of the term at k - 1 to the term at k is 1 / up(k - 1).
  t = first;
  for (let k = start; k > low && t > 0; k -= 1) {
    counter.step();
    const r = 1 / terms.up(k - 1);
    t *= r;
    sum += t;
    if (r < 1 && (t * r) / (1 - r) <= sum * NEGLIGIBLE) break;
  }
  return sum;
}

/** The binomial terms b(k; n, p), with q = 1 - p, for 0 < p < 1. */
export function binomialTerms(n: number, p: number, q: number, counter: RunCounter): Terms {
  return {
    mass: (k) => binomialMass(k, n, p, q, counter),
    up: (k) => ((n - k) * p) / ((k + 1) * q),
    mode: Math.floor((n + 1) * p),
  };
}

/**
 * The hypergeometric mass h(x; n, M, N) of 18.17.7.146, for a valid x. When the three binomial
 * coefficients are exact doubles it is their quotient; otherwise it is
 * b(x; M, p) b(n - x; N - M, p) / b(n; N, p) with p = n/N, as HYPGEOMDIST reads it
 * (`discrete/counts.ts`), so no factor underflows before the others.
 */
export function hypergeometricMass(
  x: number,
  n: number,
  m: number,
  total: number,
  counter: RunCounter
): number {
  const a = exactCombin(m, x, counter);
  const b = a === undefined ? undefined : exactCombin(total - m, n - x, counter);
  const c = b === undefined ? undefined : exactCombin(total, n, counter);
  if (a !== undefined && b !== undefined && c !== undefined) return (a * b) / c;
  const p = n / total;
  const q = (total - n) / total;
  return (
    (binomialMass(x, m, p, q, counter) * binomialMass(n - x, total - m, p, q, counter)) /
    binomialMass(n, total, p, q, counter)
  );
}

/** The hypergeometric terms of a sample of n from N with M successes. */
export function hypergeometricTerms(
  n: number,
  m: number,
  total: number,
  counter: RunCounter
): Terms {
  return {
    mass: (k) => hypergeometricMass(k, n, m, total, counter),
    up: (k) => ((m - k) * (n - k)) / ((k + 1) * (total - m - n + k + 1)),
    mode: Math.floor(((n + 1) * (m + 1)) / (total + 2)),
  };
}
