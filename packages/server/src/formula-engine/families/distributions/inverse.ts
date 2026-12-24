/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The inverse search of the distributions family (server-workbook-calculation task 4.4).
// BETAINV (ECMA-376 Part 1, 18.17.7.28), CHIINV (18.17.7.37), FINV (18.17.7.121), GAMMAINV
// (18.17.7.132) and TINV (18.17.7.325) seek the x at which their distribution has a probability.
//
// - The search keeps a bracket [low, high] around the root of a monotone function, and takes a
//   Newton step with the density as its slope. A step outside the bracket, or no finite step,
//   halves the bracket instead (by its geometric mean when the bracket spans more than a factor
//   of 16), so the bracket shrinks at each step that is not a Newton step.
// - The search ends when a step is below 1e-14 of its point. It takes at most `MAX_STEPS` steps,
//   and each step counts one step on the run counter before its probability is computed, besides
//   the steps of that computation. A search that does not end in that bound gives
//   `not-converged`: 18.17.7.28 and the other subclauses give #N/A when the search does not
//   converge or a value cannot be computed.
// - A root below `LEADING` needs no search: the first term of the power series gives the
//   probability to the last digit there, x^a / Γ(a + 1) or x^a / (a B(a, b)), and its inverse
//   is direct. A root below the least double is 0, the nearest double.
import type { RunCounter } from '../../engine-limits';
import {
  betaDensity,
  gammaDensity,
  incompleteBeta,
  incompleteGamma,
  lnBeta,
  lnGamma1p,
  type Tails,
} from './special';

/** The most steps of one inverse search. */
export const MAX_STEPS = 200;

/** The relative size of a last step that ends a search. */
const TOLERANCE = 1e-14;

/** Below this, 1 + x is 1 for a double x: a series in x is its first term. */
const LEADING = 2 ** -54;

/** The result of a search: the point, `not-converged`, or undefined when a kernel failed. */
export type Search = number | 'not-converged' | undefined;

/**
 * The root of `g` in [low, high], where `g` increases (`rising`) or decreases. `g` gives the
 * value and the slope at a point, or undefined when its kernel failed.
 */
function search(
  g: (x: number) => readonly [value: number, slope: number] | undefined,
  low: number,
  high: number,
  start: number,
  rising: boolean,
  target: number,
  counter: RunCounter
): Search {
  let x = start;
  for (let step = 0; step < MAX_STEPS; step += 1) {
    counter.step();
    const at = g(x);
    if (at === undefined) return undefined;
    const [probability, slope] = at;
    const value = probability - target;
    if (value === 0) return x;
    if (value < 0 === rising) low = x;
    else high = x;
    // A direct Newton step in a long tail can reduce the probability by
    // only a constant factor. For a small lower tail use log(x), and for
    // an exponentially decaying upper tail use x. Retain the same bracket.
    let newton = x - value / slope;
    if (probability > 0 && (probability > 2 * target || probability < target / 2)) {
      const shift = (Math.log(target) - Math.log(probability)) * (probability / slope);
      const guess = rising ? x * Math.exp(shift / x) : x + shift;
      if (!rising || (guess > low && guess < high && Number.isFinite(guess))) newton = guess;
    } else if (newton === x && Number.isFinite(slope)) {
      return x;
    }
    let next: number;
    if (Number.isFinite(newton) && newton > low && newton < high) next = newton;
    else if (!Number.isFinite(high)) next = x * 2 + 1;
    else if (low > 0 && high / low > 16) next = Math.sqrt(low) * Math.sqrt(high);
    else next = low + (high - low) / 2;
    if (Math.abs(next - x) <= TOLERANCE * Math.abs(next)) return next;
    if (Number.isFinite(high) && high - low <= TOLERANCE * Math.abs(high)) return next;
    x = next;
  }
  return 'not-converged';
}

/** Which tail of a distribution a search matches: the lower or the upper probability. */
export type Tail = keyof Tails;

/**
 * `scale` times the x >= 0 at which the standard gamma distribution of shape a has the
 * probability `target` in `tail`, for 0 < target < 1.
 */
export function inverseGamma(
  a: number,
  target: number,
  tail: Tail,
  counter: RunCounter,
  scale = 1
): Search {
  const rising = tail === 'lower';
  // P(a, x) = x^a / Γ(a + 1) (1 - a x / (a + 1) + …).
  const ln = (Math.log(rising ? target : 1 - target) + lnGamma1p(a)) / a;
  if (ln < Math.log(LEADING)) return Math.exp(ln + Math.log(scale));
  const root = search(
    (x) => {
      if (x <= 0) return [rising ? 0 : 1, rising ? 1 : -1];
      const tails = incompleteGamma(a, x, counter);
      if (tails === undefined) return undefined;
      const density = gammaDensity(a, x, counter);
      return [tails[tail], rising ? density : -density];
    },
    0,
    Number.POSITIVE_INFINITY,
    Math.max(a, Number.MIN_VALUE),
    rising,
    target,
    counter
  );
  return typeof root === 'number' ? root * scale : root;
}

/**
 * The x in [0, 1] at which the beta distribution of shapes a and b has the lower probability
 * `target`, for 0 < target < 1. It gives x and 1 - x, each with the precision of the search.
 */
export function inverseBeta(
  a: number,
  b: number,
  target: number,
  counter: RunCounter
): readonly [x: number, complement: number] | 'not-converged' | undefined {
  // Use the smaller probability and find the smaller coordinate too,
  // so forming 1 - x never erases digits of a near-zero quantile.
  if (target >= 1) return [1, 0];
  if (target > 0.5) {
    const pair = inverseBeta(b, a, 1 - target, counter);
    return !pair || pair === 'not-converged' ? pair : [pair[1], pair[0]];
  }
  // The distribution of equal shapes is symmetric about 1/2.
  if (a === b && target === 0.5) return [0.5, 0.5];
  let reflect = false;
  if (a > b) {
    const middle = incompleteBeta(a, b, 0.5, 0.5, counter);
    if (!middle) return undefined;
    if (middle.lower === target) return [0.5, 0.5];
    reflect = middle.lower < target;
  }
  const left = reflect ? b : a;
  const right = reflect ? a : b;
  // I_x(a, b) = x^a / (a B(a, b)) (1 + a (1 - b) x / (a + 1) + …).
  const mass = Math.log(reflect ? 1 - target : target);
  const first = Math.exp((mass + Math.log(left) + lnBeta(left, right)) / left);
  if (first * Math.max(1, right) < LEADING) return reflect ? [1, first] : [first, 1];
  const root = search(
    (x) => {
      const tails = incompleteBeta(left, right, x, 1 - x, counter);
      if (tails === undefined) return undefined;
      const density = x > 0 ? betaDensity(left, right, x, 1 - x, counter) : 0;
      return reflect ? [tails.upper, -density] : [tails.lower, density];
    },
    0,
    0.5,
    Math.min(0.5, left / (left + right)),
    !reflect,
    target,
    counter
  );
  if (typeof root !== 'number') return root;
  return reflect ? [1 - root, root] : [root, 1 - root];
}
