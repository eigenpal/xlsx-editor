/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// BESSELI (18.17.7.23), BESSELJ (18.17.7.24), BESSELK (18.17.7.25) and BESSELY (18.17.7.26) of
// ECMA-376 Part 1: the Bessel functions of integer order n of a real x.
//
// The subclauses state each function and no method or accuracy. Each method here is a standard
// identity of the function, used where it is stable, with a fixed bound on its work:
//
// - |x| < 1: the power series (18.17.7.24 for J), and the series of Y0, Y1, K0 and K1 with the
//   logarithm term.
// - 1 <= |x| <= 25: J and I by backward recurrence from an order past both n and x, normalized
//   by J0 + 2(J2 + J4 + ...) = 1 and I0 + 2(I1 + I2 + ...) = e^x. Y0 and Y1 come from the same
//   pass by the Neumann series in J0, J1, J2, ...
// - |x| > 25: J0, J1, Y0 and Y1 by the asymptotic expansion of Hankel, then the order by forward
//   recurrence, which is stable for J up to the order x and for Y at every order.
// - K0 and K1 for x > 1: the integral of e^(-x cosh t) cosh(nt) over t from 0, by the trapezoidal
//   rule, which converges exponentially for this integrand. K by forward recurrence.
//
// Rules of the subclauses and the evidence where they are silent:
// - n is truncated to an integer. A negative n is #NUM! (each subclause).
// - K and Y have a pole at x = 0 and are not real numbers for x < 0. The subclauses give no value
//   and no error for these, so they are not calculated.
// - A finite result past the largest double is #NUM! (18.17.5.4).
// - The example of 18.17.7.25 prints 3.904137225 for BESSELK(2.345,5). The formula of the
//   subclause gives 3.904137192, and the formula decides.
// - A call whose recurrence would need more than `MAX_LOOP` steps, and whose result is not known
//   to underflow or overflow, is not calculated.
import { errorValue, numberResult, type Stop } from '../../../formula/formula-values';
import type { RunCounter } from '../../engine-limits';
import { eager, ONE, type FunctionEntry } from '../../functions/table';
import { firstStopOf, notCalculated, numberOf } from './engineering-args';

/** The most steps of one recurrence or one series of a call. */
export const MAX_LOOP = 4096;
/** From this |x|, J0, J1, Y0 and Y1 use the expansion of Hankel. */
const ASYMPTOTIC_FROM = 25;
/** Euler's constant gamma, as the nearest double. */
const EULER = 0.5772156649015329;
/** The rescale factor of a recurrence, which keeps its values finite. */
const SCALE = 1e-250;
/** The value that triggers a rescale. */
const LARGE = 1e250;

/** A computed value, or `work` when the call needs more than the bound. */
type Outcome = number | 'work';

/** ln(n!) for an integer n >= 0: a sum below 20, else Stirling's series. */
function lnFactorial(n: number): number {
  if (n < 20) {
    let s = 0;
    for (let k = 2; k <= n; k += 1) s += Math.log(k);
    return s;
  }
  return n * Math.log(n) - n + 0.5 * Math.log(2 * Math.PI * n) + 1 / (12 * n) - 1 / (360 * n ** 3);
}

/**
 * Whether J_n(x) and I_n(x) round to 0. Both are at most (x/2)^n / n! * e^(x^2 / (4(n+1))), and
 * below e^-746 a double rounds to 0.
 */
function underflows(n: number, ax: number): boolean {
  if (n === 0) return false;
  return n * Math.log(ax / 2) - lnFactorial(n) + (ax * ax) / (4 * (n + 1)) < -746;
}

/** The power series of J_n (sign -1) or I_n (sign 1) for |x| < 1, one step for each term. */
function powerSeries(n: number, ax: number, sign: 1 | -1, counter: RunCounter): number {
  counter.step(n);
  let term = 1;
  for (let k = 1; k <= n; k += 1) term *= ax / 2 / k;
  const q = (sign * ax * ax) / 4;
  let sum = term;
  for (let k = 1; k < 60; k += 1) {
    counter.step();
    term *= q / (k * (n + k));
    sum += term;
    if (Math.abs(term) <= Math.abs(sum) * 1e-17) break;
  }
  return sum;
}

/** A value of a recurrence and the count of rescales when it was taken. */
interface Taken {
  value: number;
  scale: number;
}

/** The ratio of a taken value to a final value, after the later rescales. */
function ratio(taken: Taken, total: number, scale: number): number {
  let r = taken.value / total;
  for (let s = taken.scale; s < scale && r !== 0; s += 1) r *= SCALE;
  return r;
}

/** The start order of a backward recurrence: past n and x, and even. */
function startOrder(n: number, ax: number): number {
  const top = Math.max(n, ax);
  const m = Math.ceil(top + 16 + Math.sqrt(160 * top));
  return m % 2 === 0 ? m : m + 1;
}

/** The results of one backward recurrence of J, with the sums of the Neumann series. */
interface JPass {
  readonly jn: number;
  readonly j0: number;
  readonly j1: number;
  /** sum over k >= 1 of (-1)^(k+1) J_2k / k. */
  readonly s0: number;
  /** sum over k >= 1 of (-1)^(k+1) (J_(2k-1) - J_(2k+1)) / k. */
  readonly s1: number;
}

/** J_n, J0 and J1, and the Neumann sums, by backward recurrence, for 1 <= x. */
function jPass(n: number, ax: number, counter: RunCounter): JPass | 'work' {
  const m = startOrder(n, ax);
  if (m > MAX_LOOP) return 'work';
  counter.step(m);
  let above = 0; // v[k+1]
  let at = 1; // v[k]
  let norm = 0;
  let s0 = 0;
  let s1 = 0;
  let scale = 0;
  const jn: Taken = { value: 0, scale: 0 };
  const j1: Taken = { value: 0, scale: 0 };
  for (let k = m; k >= 1; k -= 1) {
    const below = ((2 * k) / ax) * at - above; // v[k-1]
    const i = k - 1;
    if (i % 2 === 1) {
      const half = (i + 1) / 2;
      const sign = half % 2 === 1 ? 1 : -1;
      s0 += (sign * at) / half;
      s1 += (sign * (below - above)) / half;
    } else norm += i === 0 ? below : 2 * below;
    if (i === n) Object.assign(jn, { value: below, scale });
    if (i === 1) Object.assign(j1, { value: below, scale });
    above = at;
    at = below;
    if (Math.abs(at) > LARGE) {
      above *= SCALE;
      at *= SCALE;
      norm *= SCALE;
      s0 *= SCALE;
      s1 *= SCALE;
      scale += 1;
    }
  }
  return {
    jn: ratio(jn, norm, scale),
    j0: at / norm,
    j1: ratio(j1, norm, scale),
    s0: s0 / norm,
    s1: s1 / norm,
  };
}

/** J_nu and Y_nu for nu 0 or 1 and x > 25, by the asymptotic expansion of Hankel. */
function hankel(nu: 0 | 1, x: number, counter: RunCounter): { j: number; y: number } {
  const mu = 4 * nu * nu;
  let p = 1;
  let q = 0;
  let term = 1;
  for (let k = 1; k <= 60; k += 1) {
    counter.step();
    const next = (term * (mu - (2 * k - 1) ** 2)) / (8 * k * x);
    // The terms fall to their least near k = 2x; at x > 25 they pass 1e-17 well before.
    if (Math.abs(next) > Math.abs(term)) break;
    term = next;
    const phase = k % 4;
    if (phase === 1) q += term;
    else if (phase === 2) p -= term;
    else if (phase === 3) q -= term;
    else p += term;
    if (Math.abs(term) < 1e-17) break;
  }
  const s = Math.sin(x);
  const c = Math.cos(x);
  // chi = x - (nu/2 + 1/4) pi, from sin x and cos x, which avoids the rounding of x - chi.
  const cosChi = nu === 0 ? (c + s) / Math.SQRT2 : (s - c) / Math.SQRT2;
  const sinChi = nu === 0 ? (s - c) / Math.SQRT2 : -(s + c) / Math.SQRT2;
  const amp = Math.sqrt(2 / (Math.PI * x));
  return { j: amp * (p * cosChi - q * sinChi), y: amp * (p * sinChi + q * cosChi) };
}

/** J_n(x) for n >= 0. */
function besselJ(n: number, x: number, counter: RunCounter): Outcome {
  if (x === 0) return n === 0 ? 1 : 0;
  const ax = Math.abs(x);
  const sign = x < 0 && n % 2 === 1 ? -1 : 1;
  if (underflows(n, ax)) return 0;
  if (ax < 1) return sign * powerSeries(n, ax, -1, counter);
  if (ax <= ASYMPTOTIC_FROM || n > ax) {
    const pass = jPass(n, ax, counter);
    return pass === 'work' ? pass : sign * pass.jn;
  }
  const j0 = hankel(0, ax, counter).j;
  if (n === 0) return j0;
  const j1 = hankel(1, ax, counter).j;
  if (n > MAX_LOOP) return 'work';
  counter.step(n);
  let previous = j0;
  let current = j1;
  for (let k = 1; k < n; k += 1)
    [previous, current] = [current, ((2 * k) / ax) * current - previous];
  return sign * current;
}

/**
 * Forward recurrence f_(k+1) = (2k/x) f_k + sign f_(k-1) from f_0 and f_1 to f_n. Y and K grow
 * with the order, so an overflow ends the recurrence: they stay infinite.
 */
function forward(
  n: number,
  ax: number,
  f0: number,
  f1: number,
  sign: 1 | -1,
  counter: RunCounter
): Outcome {
  const result = forwardScaled(n, ax, f0, f1, sign, counter, false);
  return result === 'work' ? result : result.value;
}

/**
 * The forward recurrence, with values rescaled past 1e250 when `rescale` is set: f_n is
 * `value` times e^`logScale`.
 */
function forwardScaled(
  n: number,
  ax: number,
  f0: number,
  f1: number,
  sign: 1 | -1,
  counter: RunCounter,
  rescale: boolean
): { value: number; logScale: number } | 'work' {
  if (n === 0) return { value: f0, logScale: 0 };
  let previous = f0;
  let current = f1;
  let logScale = 0;
  for (let k = 1; k < n; k += 1) {
    if (k > MAX_LOOP) return 'work';
    counter.step();
    [previous, current] = [current, ((2 * k) / ax) * current + sign * previous];
    if (rescale && Math.abs(current) > LARGE) {
      previous *= SCALE;
      current *= SCALE;
      logScale -= Math.log(SCALE);
    }
    if (!Number.isFinite(current)) break;
  }
  return { value: current, logScale };
}

/** Y0 and Y1 for 0 < x < 1, by their series with the logarithm term. */
function ySeries(x: number, counter: RunCounter): { y0: number; y1: number } {
  const lead = Math.log(x / 2) + EULER;
  const q = (x * x) / 4;
  let j0 = 1;
  let j1 = x / 2;
  let a0 = 0; // sum of (-1)^(k+1) H_k q^k / (k!)^2
  let a1 = 0; // sum of (-1)^k (psi(k+1) + psi(k+2)) (x/2)^(2k+1) / (k!(k+1)!)
  let t0 = 1; // q^k / (k!)^2
  let t1 = x / 2; // (x/2)^(2k+1) / (k!(k+1)!)
  let h = 0; // H_k
  a1 += (-EULER + (1 - EULER)) * t1;
  for (let k = 1; k < 40; k += 1) {
    counter.step();
    t0 *= q / (k * k);
    t1 *= q / (k * (k + 1));
    h += 1 / k;
    const sign = k % 2 === 1 ? 1 : -1;
    j0 += -sign * t0;
    j1 += -sign * t1;
    a0 += sign * h * t0;
    a1 += -sign * (2 * (h - EULER) + 1 / (k + 1)) * t1;
    if (t0 < 1e-18 && t1 < 1e-18) break;
  }
  return {
    y0: (2 / Math.PI) * (lead * j0 + a0),
    y1: -2 / (Math.PI * x) + (2 / Math.PI) * Math.log(x / 2) * j1 - a1 / Math.PI,
  };
}

/** Y_n(x) for n >= 0 and x > 0. */
function besselY(n: number, x: number, counter: RunCounter): Outcome {
  let y0: number;
  let y1: number;
  if (x < 1) ({ y0, y1 } = ySeries(x, counter));
  else if (x <= ASYMPTOTIC_FROM) {
    const pass = jPass(0, x, counter);
    if (pass === 'work') return pass;
    const lead = Math.log(x / 2) + EULER;
    y0 = (2 / Math.PI) * lead * pass.j0 + (4 / Math.PI) * pass.s0;
    y1 = (-2 / (Math.PI * x)) * pass.j0 + (2 / Math.PI) * lead * pass.j1 - (2 / Math.PI) * pass.s1;
  } else {
    y0 = hankel(0, x, counter).y;
    y1 = hankel(1, x, counter).y;
  }
  return forward(n, x, y0, y1, -1, counter);
}

/** I_n(x) for 1 <= x, by backward recurrence normalized by e^x, or the large-x expansion. */
function iLarge(n: number, ax: number, counter: RunCounter): Outcome {
  if (ax >= 2 * n * n + 50) {
    // I_n(x) ~ e^x / sqrt(2 pi x) * sum of (-1)^k a_k(n) / x^k, which converges to 1e-17 here.
    const mu = 4 * n * n;
    let term = 1;
    let sum = 1;
    for (let k = 1; k <= 60; k += 1) {
      counter.step();
      term *= -(mu - (2 * k - 1) ** 2) / (8 * k * ax);
      sum += term;
      if (Math.abs(term) < 1e-17) break;
    }
    const half = Math.exp(ax / 2);
    return half * ((half / Math.sqrt(2 * Math.PI * ax)) * sum);
  }
  const m = startOrder(n, ax);
  if (m > MAX_LOOP) return 'work';
  counter.step(m);
  let above = 0;
  let at = 1;
  let norm = 0;
  let scale = 0;
  const taken: Taken = { value: 0, scale: 0 };
  for (let k = m; k >= 1; k -= 1) {
    const below = ((2 * k) / ax) * at + above;
    norm += k === 1 ? below : 2 * below;
    if (k - 1 === n) Object.assign(taken, { value: below, scale });
    above = at;
    at = below;
    if (at > LARGE) {
      above *= SCALE;
      at *= SCALE;
      norm *= SCALE;
      scale += 1;
    }
  }
  // I_n = e^x * v_n / norm. The halves of e^x keep a result near the largest double finite.
  const r = ratio(taken, norm, scale);
  const half = Math.exp(ax / 2);
  return Number.isFinite(half) ? half * r * half : Math.exp(ax + Math.log(r));
}

/** I_n(x) for n >= 0. */
function besselI(n: number, x: number, counter: RunCounter): Outcome {
  if (x === 0) return n === 0 ? 1 : 0;
  const ax = Math.abs(x);
  const sign = x < 0 && n % 2 === 1 ? -1 : 1;
  if (underflows(n, ax)) return 0;
  const value = ax < 1 ? powerSeries(n, ax, 1, counter) : iLarge(n, ax, counter);
  return value === 'work' ? value : sign * value;
}

/** K0 and K1 for 0 < x <= 1, by their series with the logarithm term. */
function kSeries(x: number, counter: RunCounter): { k0: number; k1: number } {
  const q = (x * x) / 4;
  const lead = Math.log(x / 2);
  let i0 = 1;
  let i1 = x / 2;
  let t0 = 1; // q^k / (k!)^2
  let t1 = 1; // q^k / (k!(k+1)!)
  let h = 0; // H_k
  let a0 = 0; // sum of H_k q^k / (k!)^2
  let a1 = 1 - 2 * EULER; // sum of (psi(k+1) + psi(k+2)) q^k / (k!(k+1)!)
  for (let k = 1; k < 40; k += 1) {
    counter.step();
    t0 *= q / (k * k);
    t1 *= q / (k * (k + 1));
    h += 1 / k;
    i0 += t0;
    i1 += (x / 2) * t1;
    a0 += h * t0;
    a1 += (2 * (h - EULER) + 1 / (k + 1)) * t1;
    if (t0 < 1e-18) break;
  }
  return { k0: -(lead + EULER) * i0 + a0, k1: 1 / x + lead * i1 - (x / 4) * a1 };
}

/**
 * e^x K_nu(x) for nu 0 or 1 and x > 1: the integral of e^(-x (cosh t - 1)) cosh(nu t) over t
 * from 0, with t = u / sqrt(x) and the trapezoidal rule of step 0.25 in u. The integrand is
 * entire and falls faster than exponentially, so the error is far below 1e-16. cosh t - 1 is
 * 2 sinh^2(t/2), which has no cancellation.
 */
function kScaled(nu: 0 | 1, x: number, counter: RunCounter): number {
  const s = 1 / Math.sqrt(x);
  const h = 0.25;
  let sum = 0.5;
  for (let j = 1; j < 400; j += 1) {
    counter.step();
    const t = j * h * s;
    const f = Math.exp(-2 * x * Math.sinh(t / 2) ** 2) * (nu === 0 ? 1 : Math.cosh(t));
    sum += f;
    if (f < sum * 1e-18) break;
  }
  return h * s * sum;
}

/** K_n(x) for n >= 0 and x > 0. */
function besselK(n: number, x: number, counter: RunCounter): Outcome {
  let k0: number;
  let k1: number;
  if (x <= 1) {
    ({ k0, k1 } = kSeries(x, counter));
    return forward(n, x, k0, k1, 1, counter);
  }
  // The recurrence is linear, so it runs on e^x K, which does not underflow, with rescales.
  // Without a rescale, e^-x multiplies the value; after one, ln and exp join the scales, which
  // costs about x * 1e-16 of relative accuracy in that rare range.
  k0 = kScaled(0, x, counter);
  k1 = kScaled(1, x, counter);
  const scaled = forwardScaled(n, x, k0, k1, 1, counter, true);
  if (scaled === 'work') return scaled;
  if (scaled.logScale === 0) return scaled.value * expNeg(x);
  return Math.exp(Math.log(scaled.value) + scaled.logScale - x);
}

/** e^-x for x > 1: two halves past 700, which keep the digits that one exp of -x loses. */
function expNeg(x: number): number {
  if (x < 700) return Math.exp(-x);
  const half = Math.exp(-x / 2);
  return half * half;
}

/** An entry of one Bessel function of x and n. */
function bessel(
  name: string,
  compute: (n: number, x: number, counter: RunCounter) => Outcome | Stop,
  domain: 'all' | 'positive'
): FunctionEntry {
  return eager(2, 2, ONE, (args, context) => {
    const stop = firstStopOf(args);
    if (stop) return stop;
    const x = numberOf(args[0]!, context.counter);
    if (typeof x !== 'number') return x;
    const order = numberOf(args[1]!, context.counter);
    if (typeof order !== 'number') return order;
    const n = Math.trunc(order);
    if (n < 0) return errorValue('#NUM!');
    if (domain === 'positive' && x <= 0) return notCalculated(name);
    const value = compute(n, x, context.counter);
    if (value === 'work') return notCalculated(name);
    return typeof value === 'number' ? numberResult(value) : value;
  });
}

/** The entries of the Bessel functions, by folded name. */
export function besselEntries(): ReadonlyMap<string, FunctionEntry> {
  return new Map<string, FunctionEntry>([
    ['BESSELI', bessel('BESSELI', besselI, 'all')],
    ['BESSELJ', bessel('BESSELJ', besselJ, 'all')],
    ['BESSELK', bessel('BESSELK', besselK, 'positive')],
    ['BESSELY', bessel('BESSELY', besselY, 'positive')],
  ]);
}

/** The Bessel functions without their entries, for tests of the methods. */
export const BESSEL_METHODS = { besselI, besselJ, besselK, besselY } as const;
