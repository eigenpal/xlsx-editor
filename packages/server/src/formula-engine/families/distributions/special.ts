/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The special functions of the distributions family (server-workbook-calculation task 4.4): the
// logarithm of the gamma function, the logarithm of the beta function, and the regularized
// incomplete gamma and beta functions. Each is written here from its mathematical definition.
//
// - ln Γ(z) for z >= 10 is the Stirling series (z - 1/2) ln z - z + ln(2π)/2 + δ(z), with the
//   seven Bernoulli terms of δ(z) = Σ B(2k) / (2k (2k-1) z^(2k-1)). The first omitted term is
//   below 3e-17 at z = 10. For z < 10 the recurrence Γ(z) = Γ(z + n) / (z (z+1) ... (z+n-1))
//   moves z to 10 or more, with at most 10 factors. For z <= 2.5 the series of ln Γ about 2 keeps
//   the relative precision near the zeros of ln Γ at 1 and 2.
// - ln B(a, b) and the leading factors of the incomplete functions use the Stirling form for
//   large arguments, with log1p, so that no difference of two large logarithms loses precision.
// - P(a, x) and Q(a, x) use the power series below x = a + 1 and the continued fraction above it.
//   I_x(a, b) uses its continued fraction on the side x < (a + 1) / (a + b + 2), and the symmetry
//   I_x(a, b) = 1 - I_(1-x)(b, a) on the other side. The tail that a caller needs is the one that
//   the expansion gives directly, where it can be small.
// - Bounds: each series and continued fraction takes at most `MAX_TERMS` terms, and each term
//   counts one step on the run counter before it is computed. A function that does not converge
//   in that bound gives undefined, and its caller refuses the call or gives #N/A.
import type { RunCounter } from '../../engine-limits';

/** The most terms of one series or continued fraction. */
export const MAX_TERMS = 10_000;

/** The relative size of a last term that ends an expansion: one unit in the last place of 1. */
const EPSILON = Number.EPSILON;
/** The smallest magnitude that a continued fraction keeps, so that no division is by zero. */
const TINY = 1e-300;
/** ln(2π) / 2. */
const HALF_LN_2PI = 0.5 * Math.log(2 * Math.PI);

/** δ(z) = ln Γ(z) - ((z - 1/2) ln z - z + ln(2π)/2) for z >= 10: seven Bernoulli terms. */
export function stirlingDelta(z: number): number {
  const w = 1 / (z * z);
  return (
    (1 / 12 +
      w *
        (-1 / 360 +
          w * (1 / 1260 + w * (-1 / 1680 + w * (1 / 1188 + w * (-691 / 360360 + w / 156)))))) /
    z
  );
}

/** 1 - γ, with the Euler constant γ = 0.57721566490153286…. */
const ONE_LESS_EULER = 0.42278433509846713;

/**
 * (-1)^k (ζ(k) - 1) / k for k = 2 to 28, from ζ(k) - 1 = Σ n^-k for n >= 2: the terms below 1000,
 * and N^(1-k)/(k-1) + N^-k/2 + k N^(-k-1)/12 for the rest from N = 1000 (Euler-Maclaurin).
 */
const LN_GAMMA_SERIES: readonly number[] = Array.from({ length: 27 }, (_, i) => {
  const k = i + 2;
  let sum = 1000 ** (1 - k) / (k - 1) + 1000 ** -k / 2 + (k * 1000 ** (-k - 1)) / 12;
  for (let n = 999; n >= 2; n -= 1) sum += n ** -k;
  return (k % 2 === 0 ? sum : -sum) / k;
});

/** ln Γ(2 + u) = (1 - γ) u + Σ (-1)^k (ζ(k) - 1) u^k / k, for |u| <= 1/2. */
function lnGammaAt2(u: number): number {
  let sum = 0;
  for (let i = LN_GAMMA_SERIES.length - 1; i >= 0; i -= 1) sum = sum * u + LN_GAMMA_SERIES[i]!;
  return u * (ONE_LESS_EULER + u * sum);
}

/** ln Γ(1 + u) for u > -1/2, with the relative precision of a small u. */
export const lnGamma1p = (u: number): number =>
  u <= 0.5 ? lnGammaAt2(u) - Math.log1p(u) : lnGamma(1 + u);

/** ln Γ(z) for z > 0. */
export function lnGamma(z: number): number {
  if (z < 0.5) return lnGamma1p(z) - Math.log(z);
  if (z < 1.5) return lnGamma1p(z - 1);
  if (z <= 2.5) return lnGammaAt2(z - 2);
  if (z >= 10) return (z - 0.5) * Math.log(z) - z + HALF_LN_2PI + stirlingDelta(z);
  let product = 1;
  let shifted = z;
  while (shifted < 10) {
    product *= shifted;
    shifted += 1;
  }
  return lnGamma(shifted) - Math.log(product);
}

/** ln B(a, b) = ln Γ(a) + ln Γ(b) - ln Γ(a + b) for a, b > 0. */
export function lnBeta(a: number, b: number): number {
  const p = Math.min(a, b);
  const q = Math.max(a, b);
  if (q < 10) return lnGamma(p) + lnGamma(q) - lnGamma(p + q);
  // ln Γ(q) - ln Γ(q + p) in the Stirling form: -(q - 1/2) log1p(p/q) - p ln(q + p) + p + δ terms.
  const tail = -(q - 0.5) * Math.log1p(p / q) - p * Math.log(q + p) + p;
  if (p < 10) return lnGamma(p) + tail + stirlingDelta(q) - stirlingDelta(q + p);
  return (
    HALF_LN_2PI -
    0.5 * Math.log(q) +
    (p - 0.5) * Math.log(p / (p + q)) +
    q * Math.log1p(-p / (p + q)) +
    stirlingDelta(p) +
    stirlingDelta(q) -
    stirlingDelta(p + q)
  );
}

/** ln t for t in (0, 1], from t and its complement 1 - t, each given with full precision. */
const lnOf = (t: number, complement: number) => (t < 0.5 ? Math.log(t) : Math.log1p(-complement));

/** log1p(u) - u for u > -1, by its series for |u| < 1/2, with at most 60 counted terms. */
export function log1pmx(u: number, counter: RunCounter): number {
  if (Math.abs(u) >= 0.5) return Math.log1p(u) - u;
  // -u²/2 + u³/3 - u⁴/4 + ...: a term of index k is at most 2^-k / k.
  let sum = 0;
  let power = u;
  for (let k = 2; k <= 60; k += 1) {
    counter.step();
    power *= -u;
    const term = power / k;
    sum += term;
    if (Math.abs(term) <= EPSILON * Math.abs(sum)) break;
  }
  return sum;
}

/** a ln x - x - ln Γ(a) for a, x > 0: the logarithm of x^a e^-x / Γ(a). */
export function gammaLogFront(a: number, x: number, counter: RunCounter): number {
  // ECMA-376 Part 1, 18.17.7.131. Far below the mode, (x-a)/a can
  // round to -1 even though the result is a representable positive probability.
  if (a < 10 || x < a / 2) return a * Math.log(x) - x - lnGamma(a);
  // a (ln(1 + u) - u) + ln(a)/2 - ln(2π)/2 - δ(a), with u = (x - a) / a.
  return a * log1pmx((x - a) / a, counter) + 0.5 * Math.log(a) - HALF_LN_2PI - stirlingDelta(a);
}

/**
 * a ln x + b ln y - ln B(a, b), for x in (0, 1) and y = 1 - x: the logarithm of x^a y^b / B(a, b).
 * Near the mode of large shapes it is a (ln(1 + u) - u) + b (ln(1 + v) - v), with u and v the
 * relative distances of x and y from a / (a + b) and b / (a + b), so that no large logarithms
 * cancel.
 */
export function betaLogFront(
  a: number,
  b: number,
  x: number,
  y: number,
  counter: RunCounter
): number {
  const u = (x * b - y * a) / a;
  const v = (y * a - x * b) / b;
  if (Math.min(a, b) < 10 || !(u > -0.5 && v > -0.5))
    return a * lnOf(x, y) + b * lnOf(y, x) - lnBeta(a, b);
  const root = 0.5 * (Math.log(a) + Math.log(b / (a + b)));
  const deltas = stirlingDelta(a) + stirlingDelta(b) - stirlingDelta(a + b);
  return a * log1pmx(u, counter) + b * log1pmx(v, counter) + root - HALF_LN_2PI - deltas;
}

/** The lower and upper tails of one distribution: they add to 1. */
export interface Tails {
  readonly lower: number;
  readonly upper: number;
}

/**
 * P(a, x) and Q(a, x), the regularized incomplete gamma functions, for a > 0 and x >= 0, or
 * undefined when the expansion does not converge in `MAX_TERMS` terms.
 */
export function incompleteGamma(a: number, x: number, counter: RunCounter): Tails | undefined {
  if (x <= 0) return { lower: 0, upper: 1 };
  if (x === Number.POSITIVE_INFINITY) return { lower: 1, upper: 0 };
  if (x < a + 1) {
    // P = x^a e^-x / Γ(a + 1) Σ x^n / ((a + 1) ... (a + n)).
    let sum = 1;
    let term = 1;
    for (let n = 1; ; n += 1) {
      if (n > MAX_TERMS) return undefined;
      counter.step();
      term *= x / (a + n);
      sum += term;
      if (term <= EPSILON * sum) break;
    }
    const lower = Math.min(1, Math.exp(gammaLogFront(a, x, counter) - Math.log(a)) * sum);
    return { lower, upper: 1 - lower };
  }
  // Q = x^a e^-x / Γ(a) · 1/(x+1-a- 1(1-a)/(x+3-a- 2(2-a)/(x+5-a- ...))), by the modified Lentz
  // method.
  let b = x + 1 - a;
  let c = 1 / TINY;
  let d = 1 / b;
  let h = d;
  for (let i = 1; ; i += 1) {
    if (i > MAX_TERMS) return undefined;
    counter.step();
    const an = -i * (i - a);
    b += 2;
    d = an * d + b;
    if (Math.abs(d) < TINY) d = TINY;
    c = b + an / c;
    if (Math.abs(c) < TINY) c = TINY;
    d = 1 / d;
    const delta = d * c;
    h *= delta;
    if (Math.abs(delta - 1) <= EPSILON) break;
  }
  const upper = Math.min(1, Math.exp(gammaLogFront(a, x, counter)) * h);
  return { lower: 1 - upper, upper };
}

/** The continued fraction of I_x(a, b) without its leading factor, or undefined. */
function betaFraction(a: number, b: number, x: number, counter: RunCounter): number | undefined {
  const qab = a + b;
  const qap = a + 1;
  const qam = a - 1;
  let c = 1;
  let d = 1 - (qab * x) / qap;
  if (Math.abs(d) < TINY) d = TINY;
  d = 1 / d;
  let h = d;
  for (let m = 1; ; m += 1) {
    if (m > MAX_TERMS) return undefined;
    counter.step();
    const m2 = 2 * m;
    // The even step d(2m) = m (b - m) x / ((a + 2m - 1)(a + 2m)).
    let aa = (m * (b - m) * x) / ((qam + m2) * (a + m2));
    d = 1 + aa * d;
    if (Math.abs(d) < TINY) d = TINY;
    c = 1 + aa / c;
    if (Math.abs(c) < TINY) c = TINY;
    d = 1 / d;
    h *= d * c;
    // The odd step d(2m+1) = -(a + m)(a + b + m) x / ((a + 2m)(a + 2m + 1)).
    aa = (-(a + m) * (qab + m) * x) / ((a + m2) * (qap + m2));
    d = 1 + aa * d;
    if (Math.abs(d) < TINY) d = TINY;
    c = 1 + aa / c;
    if (Math.abs(c) < TINY) c = TINY;
    d = 1 / d;
    const delta = d * c;
    h *= delta;
    if (Math.abs(delta - 1) <= EPSILON) return h;
  }
}

/**
 * I_x(a, b) and 1 - I_x(a, b), the regularized incomplete beta function, for a, b > 0 and
 * x in [0, 1], with y = 1 - x given by the caller with full precision; or undefined when the
 * continued fraction does not converge in `MAX_TERMS` terms. A caller whose x is below the double
 * range, but whose logarithm is not, gives that logarithm as `lnX`: the leading factor then keeps
 * the small value, such as the tail of the t distribution of one degree of freedom past 1E+150.
 */
export function incompleteBeta(
  a: number,
  b: number,
  x: number,
  y: number,
  counter: RunCounter,
  lnX?: number
): Tails | undefined {
  if (x <= 0 && lnX === undefined) return { lower: 0, upper: 1 };
  if (y <= 0) return { lower: 1, upper: 0 };
  const front = Math.exp(
    lnX === undefined ? betaLogFront(a, b, x, y, counter) : a * lnX + b * lnOf(y, x) - lnBeta(a, b)
  );
  if (x < (a + 1) / (a + b + 2)) {
    const fraction = betaFraction(a, b, x, counter);
    if (fraction === undefined) return undefined;
    const lower = Math.min(1, (front * fraction) / a);
    return { lower, upper: 1 - lower };
  }
  const fraction = betaFraction(b, a, y, counter);
  if (fraction === undefined) return undefined;
  const upper = Math.min(1, (front * fraction) / b);
  return { lower: 1 - upper, upper };
}

/**
 * The pair [1 / (1 + r), r / (1 + r)] for r >= 0, each with full precision: the argument and its
 * complement of I in the F and t distributions. An infinite r gives [0, 1].
 */
export function split(r: number): readonly [number, number] {
  if (r === Number.POSITIVE_INFINITY) return [0, 1];
  return [1 / (1 + r), r / (1 + r)];
}

/**
 * The argument w = 1 / (1 + r²), its complement, and ln w past 1E+150, for r = x / √k >= 0: the
 * argument of I in the t distribution.
 */
export function splitSquare(r: number): readonly [number, number, number | undefined] {
  if (r > 1e150) return [1 / r / r, 1, -2 * Math.log(r)];
  const [w, v] = split(r * r);
  return [w, v, undefined];
}

/** The density of the standard gamma distribution of shape a at x > 0. */
export function gammaDensity(a: number, x: number, counter: RunCounter): number {
  const front = gammaLogFront(a, x, counter);
  return front < -700 ? Math.exp(front - Math.log(x)) : Math.exp(front) / x;
}

/** The density of the beta distribution of shapes a and b at x in (0, 1), with y = 1 - x. */
export function betaDensity(
  a: number,
  b: number,
  x: number,
  y: number,
  counter: RunCounter
): number {
  return Math.exp(betaLogFront(a, b, x, y, counter) - lnOf(x, y) - lnOf(y, x));
}
