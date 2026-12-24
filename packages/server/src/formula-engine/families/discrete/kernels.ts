/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The numerical kernels of the discrete family (server task 4.4): the probability mass of the
// binomial and the Poisson distributions, and their cumulative sums. The mathematical formulas
// are those of ECMA-376 Part 1, 18.17.7.32 (BINOMDIST) and 18.17.7.254 (POISSON). `inverse.ts`
// holds the inverse of 18.17.7.64 (CRITBINOM).
//
// - A mass whose binomial coefficient is an exact double is the product of the formula, so
//   that a term of a dyadic probability is exact (`BINOMDIST(1,2,0.5,FALSE)` is 0.5). Another
//   mass is computed in logarithms in a form that cancels no large terms: with Stirling's
//   formula, ln k! = k ln k − k + ½ ln(2πk) + δ(k), the logarithm of b(x; n, p) is
//   δ(n) − δ(x) − δ(n − x) − D(x, np) − D(n − x, nq) + ½ ln(n / (2πx(n − x))), where
//   D(x, m) = x ln(x/m) + m − x. D is read from a series when x is near m. The logarithm of the
//   Poisson mass is −δ(x) − D(x, λ) − ½ ln(2πx).
// - A cumulative sum adds the terms of the shorter tail, from the term next to the mean toward
//   the end of the support: each term is the last one times the ratio of two neighbouring
//   terms, and the ratios fall as the terms leave the mean. The sum stops at the end of the
//   support, at a term of 0, or when the rest of the tail, at most term · r / (1 − r) for the
//   ratio r, cannot change the sum. The other tail is 1 minus the sum.
// - Each term and each series term counts one step of the run, so a call whose terms near the
//   mean are more than the step cap allows reaches the cap.
import type { RunCounter } from '../../engine-limits';

/** The largest integer that a double counts in steps of one. */
export const MAX_COUNT = Number.MAX_SAFE_INTEGER;

const LN_SQRT_2PI = 0.5 * Math.log(2 * Math.PI);
/** A sum stops when the rest of its tail is below this part of the sum. */
const NEGLIGIBLE = 2 ** -54;

/** ln k! for k = 0 to 15, from the exact factorials. */
const SMALL_STIRLING_ERRORS: readonly number[] = (() => {
  const out = [0];
  let factorial = 1;
  for (let k = 1; k <= 15; k += 1) {
    factorial *= k;
    out.push(Math.log(factorial) - (k * Math.log(k) - k + LN_SQRT_2PI + 0.5 * Math.log(k)));
  }
  return out;
})();

/**
 * δ(k) = ln k! − (k ln k − k + ½ ln(2πk)), for an integer k ≥ 1: exact factorials up to 15,
 * and above the asymptotic series 1/(12k) − 1/(360k³) + 1/(1260k⁵) − 1/(1680k⁷) +
 * 1/(1188k⁹) − 691/(360360k¹¹), whose next term, 1/(156k¹³), is below 2·10⁻¹⁸ from k = 16.
 */
export function stirlingError(k: number): number {
  if (k <= 15) return SMALL_STIRLING_ERRORS[k]!;
  const k2 = k * k;
  const e = 1 / 1188 - 691 / (360360 * k2);
  return (1 / 12 - (1 / 360 - (1 / 1260 - (1 / 1680 - e / k2) / k2) / k2) / k2) / k;
}

/**
 * D(x, m) = x ln(x/m) + m − x, for x ≥ 0 and m > 0. Near m, with v = (x − m)/(x + m), it is
 * (x − m)v + 2x(v³/3 + v⁵/5 + …): |v| < 0.1, so each term is below 1/100 of the last one.
 */
export function deviance(x: number, m: number, counter: RunCounter): number {
  if (x === 0) return m;
  if (Math.abs(x - m) >= 0.1 * (x + m)) return x * Math.log(x / m) + m - x;
  const v = (x - m) / (x + m);
  const v2 = v * v;
  let sum = (x - m) * v;
  let power = 2 * x * v;
  for (let j = 1; ; j += 1) {
    counter.step();
    power *= v2;
    const next = sum + power / (2 * j + 1);
    if (next === sum) return sum;
    sum = next;
  }
}

/** 2⁵³: a product below it is an exact double. */
const EXACT_LIMIT = 2 ** 53;

/**
 * C(n, k) as an exact double, or undefined when a product of the computation would pass 2⁵³.
 * Each factor is one step. C(n, k) ≥ 2^min(k, n − k), so the loop takes at most 53 factors.
 */
export function exactCombin(n: number, k: number, counter: RunCounter): number | undefined {
  const j = Math.min(k, n - k);
  if (j < 0) return 0;
  let c = 1;
  for (let i = 1; i <= j; i += 1) {
    counter.step();
    const product = c * (n - j + i);
    if (product >= EXACT_LIMIT) return undefined;
    // c · (n − j + i) is divisible by i: it is i · C(n − j + i, i).
    c = product / i;
  }
  return c;
}

/** The smallest product of powers that a direct mass reads at full precision. */
const NORMAL_PRODUCT = 2 ** -960;

/** p^a · q^b, with q = 1 − p given exactly when p ≥ 1/2, and read as ln(1 − p) otherwise. */
function powers(p: number, q: number, a: number, b: number): number {
  const pa = a === 0 ? 1 : p ** a;
  if (b === 0) return pa;
  const qb = p >= 0.5 ? q ** b : Math.exp(b * Math.log1p(-p));
  return pa * qb;
}

/**
 * The binomial mass b(x; n, p) = C(n, x) p^x q^(n − x), for integers 0 ≤ x ≤ n and q = 1 − p,
 * with q passed so that a caller can give it exactly.
 */
export function binomialMass(
  x: number,
  n: number,
  p: number,
  q: number,
  counter: RunCounter
): number {
  if (x < 0 || x > n) return 0;
  if (p === 0) return x === 0 ? 1 : 0;
  if (q === 0) return x === n ? 1 : 0;
  if (x === 0 || x === n) return powers(p, q, x, n - x);
  const c = exactCombin(n, x, counter);
  if (c !== undefined) {
    const product = powers(p, q, x, n - x);
    if (product >= NORMAL_PRODUCT) return c * product;
  }
  const log =
    stirlingError(n) -
    stirlingError(x) -
    stirlingError(n - x) -
    deviance(x, n * p, counter) -
    deviance(n - x, n * q, counter);
  return Math.exp(log) * Math.sqrt(n / (n - x) / (2 * Math.PI * x));
}

/** 18! is the largest factorial below 2⁵³. */
const EXACT_FACTORIALS: readonly number[] = (() => {
  const out = [1];
  for (let k = 1; k <= 18; k += 1) out.push(out[k - 1]! * k);
  return out;
})();

/** The Poisson mass e^(−λ) λ^x / x!, for an integer x ≥ 0 and λ > 0. */
export function poissonMass(x: number, lambda: number, counter: RunCounter): number {
  if (x === 0) return Math.exp(-lambda);
  if (x <= 18 && lambda <= 700) {
    const power = lambda ** x;
    if (Number.isFinite(power)) return (Math.exp(-lambda) * power) / EXACT_FACTORIALS[x]!;
  }
  return Math.exp(-stirlingError(x) - deviance(x, lambda, counter)) / Math.sqrt(2 * Math.PI * x);
}

/**
 * The sum of the terms from `first` (of value `term`) toward `end`, each the last one times
 * `ratio(k)`, the ratio of the term after k to the term at k. The ratios fall along the walk.
 */
export function tailSum(
  term: number,
  first: number,
  end: number,
  direction: 1 | -1,
  ratio: (k: number) => number,
  counter: RunCounter
): number {
  let sum = 0;
  let t = term;
  for (let k = first; ; k += direction) {
    counter.step();
    sum += t;
    if (k === end) return sum;
    const r = ratio(k);
    t *= r;
    if (t === 0) return sum;
    if (r < 1 && (t * r) / (1 - r) <= sum * NEGLIGIBLE) return sum + t;
  }
}

/** The two tails at x: P(X ≤ x) and P(X > x). */
export interface Tails {
  readonly lower: number;
  readonly upper: number;
}

/** The binomial tails at an integer x, for integers n ≥ 0 and 0 ≤ x. */
export function binomialTails(
  x: number,
  n: number,
  p: number,
  q: number,
  counter: RunCounter
): Tails {
  if (x >= n) return { lower: 1, upper: 0 };
  if (x < n * p) {
    // Below the mean: the terms fall from x down to 0.
    const lower = tailSum(
      binomialMass(x, n, p, q, counter),
      x,
      0,
      -1,
      (k) => (k * q) / ((n - k + 1) * p),
      counter
    );
    return { lower, upper: 1 - lower };
  }
  // At or above the mean: the terms fall from x + 1 up to n.
  const upper = tailSum(
    binomialMass(x + 1, n, p, q, counter),
    x + 1,
    n,
    1,
    (k) => ((n - k) * p) / ((k + 1) * q),
    counter
  );
  return { lower: 1 - upper, upper };
}

/** The Poisson tails at an integer x ≥ 0, for λ > 0. */
export function poissonTails(x: number, lambda: number, counter: RunCounter): Tails {
  if (x < lambda) {
    const lower = tailSum(poissonMass(x, lambda, counter), x, 0, -1, (k) => k / lambda, counter);
    return { lower, upper: 1 - lower };
  }
  const upper = tailSum(
    poissonMass(x + 1, lambda, counter),
    x + 1,
    Infinity,
    1,
    (k) => lambda / (k + 1),
    counter
  );
  return { lower: 1 - upper, upper };
}
