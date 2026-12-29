/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.7.129, 18.17.7.235, 18.17.7.253 and 18.17.7.263.
// Keep both sides of the annuity relation in common binary units. This allows two
// large terms to cancel without losing a last payment. Only the exponential and
// the final quotient need to be rounded.
import { coefficient, ratio, rounded } from '../reductions/binary';
import type { RunCounter } from '../../engine-limits';
import { growth } from './calc';
import { fixedPoint, GROWTH_ERROR, MAX_PAIR_LOG, pairGrowth } from './compound';

const unit = 1n << 1074n;
function value(n: bigint, d: bigint) {
  if (d === 0n) return NaN;
  return d < 0n ? rounded(-n, -d) : rounded(n, d);
}

// Exponentiation by squaring with enough fractional bits for cancellation
// through the quadratic term of a tiny rate. At most 53 iterations consume
// the bits of a safe integer. Always grow the larger side of the fraction.
// The caller bounds the logarithm, so the product cannot grow without limit.
function compound(rate: number, r: bigint, periods: number, counter: RunCounter) {
  if (Math.abs(periods) === 1)
    return periods > 0 ? ([unit + r, unit] as const) : ([unit, unit + r] as const);
  const precision = BigInt(192 + 2 * Math.max(0, -Math.floor(Math.log2(Math.abs(rate)))));
  const scale = 1n << precision,
    half = scale >> 1n;
  const top = rate > 0 ? unit + r : unit;
  const bottom = rate > 0 ? unit : unit + r;
  let power = (top * scale + bottom / 2n) / bottom;
  let base = scale;
  let count = Math.abs(periods);
  for (let i = 0; i < 53 && count > 0; i++) {
    counter.step(2);
    if (count % 2) base = (base * power + half) >> precision;
    count = Math.floor(count / 2);
    if (count) power = (power * power + half) >> precision;
  }
  return rate > 0 === periods > 0 ? ([base, scale] as const) : ([scale, base] as const);
}

/**
 * The largest error of a quick result, as a share of it. It is 2^-11 of the last place of a double,
 * so it can move the result by one last place only next to a tie of the rounding.
 */
const SAFE_SHARE = 2 ** -64;

// The balance from the growth in pairs of doubles, or undefined when the two sides cancel too much
// for the bound of its error. The result is paid / r - (net / r) * growth. So the second term is
// at most the result plus the first one, and its relative error is that of the growth.
function quickBalance(
  rate: number,
  r: bigint,
  periods: number,
  paid: bigint,
  net: bigint,
  perpetual: number,
  counter: RunCounter
) {
  const count = Math.abs(periods);
  const { g, scale } = fixedPoint(pairGrowth(rate, count, counter));
  const balance =
    periods > 0 ? value(paid * scale - net * g, r * scale) : value(paid * g - net * scale, r * g);
  const error = (Math.abs(balance) + Math.abs(perpetual)) * count * GROWTH_ERROR;
  return error <= Math.abs(balance) * SAFE_SHARE ? balance : undefined;
}

// For positive rates, computing PV uses the reciprocal growth. Negative periods
// and negative payments in the same relation exchange the initial and final balances.
export function futureValue(
  rate: number,
  nper: number,
  pmt: number,
  pv: number,
  type: number,
  counter?: RunCounter
) {
  if (!Number.isFinite(pmt)) return NaN;
  if (rate <= -1) {
    const { g, a } = growth(rate, nper);
    return -(pv * g + pmt * (1 + rate * type) * a);
  }
  const initial = coefficient(pv);
  if (rate === 0) return rounded(-initial * unit - coefficient(pmt) * coefficient(nper), 1n, 2148);
  const r = coefficient(rate);
  const paid = coefficient(pmt) * (type ? unit + r : unit);
  const net = initial * r + paid;
  if (net === 0n || nper === 0) return -pv;
  const e = nper * Math.log1p(rate);
  if (counter && Number.isSafeInteger(nper) && Math.abs(e) <= 2800) {
    if (Math.abs(nper) > 1 && Math.abs(e) <= MAX_PAIR_LOG) {
      const perpetual = (pmt * (1 + rate * type)) / rate;
      const quick = quickBalance(rate, r, nper, paid, net, perpetual, counter);
      if (quick !== undefined) return quick;
    }
    const [num, den] = compound(rate, r, nper, counter);
    return value(paid * den - net * num, r * den);
  }
  if (Math.abs(e) < 0.5) {
    const delta = Math.expm1(e);
    if (delta === 0 && nper !== 0) return futureValue(0, nper, pmt, pv, type);
    return value(-initial * r * unit - net * coefficient(delta), r * unit);
  }
  // The common factor can leave the finite range while the balance stays finite.
  // Four bounded factors cover the entire product range of two binary64 inputs.
  if (e > 2800) return NaN;
  if (e < -2800) return value(paid, r);
  if (Math.abs(e) > 680) {
    const f = coefficient(Math.exp(e / 4));
    const scale = unit ** 4n;
    return value(paid * scale - net * f ** 4n, r * scale);
  }
  return value(paid * unit - net * coefficient(Math.exp(e)), r * unit);
}

export function payment(rate: number, nper: number, pv: number, fv: number, type: number) {
  if (rate <= -1) {
    const { g, a } = growth(rate, nper);
    return -(fv + pv * g) / ((1 + rate * type) * a);
  }
  const initial = coefficient(pv),
    final = coefficient(fv);
  if (nper === 0) return NaN;
  if (rate === 0) return ratio(-initial - final, coefficient(nper));
  const r = coefficient(rate);
  const e = nper * Math.log1p(rate);
  if (e === 0) return payment(0, nper, pv, fv, type);
  // Place the larger weight on the initial payment when growth is positive.
  const a = e > 0 ? initial : final;
  const b = e > 0 ? final : initial;
  const delta = coefficient(-Math.expm1(-Math.abs(e)));
  const sum =
    Math.abs(e) < 0.5
      ? (a + b) * unit - b * delta
      : a * unit + b * coefficient(Math.exp(-Math.abs(e)));
  return value((e > 0 ? -r : r) * sum, delta * (type ? r + unit : unit));
}

// ECMA-376 Part 1, 18.17.7.172 and 18.17.7.256. Use the balances at
// both ends of the schedule. Repeatedly growing a rounded payment can
// amplify its last bit until it overwhelms the principal.
export function component(
  rate: number,
  k: number,
  n: number,
  pv: number,
  fv: number,
  t: 0 | 1,
  interest: boolean
): number {
  if (t === 1 && k === 1) return interest ? 0 : payment(rate, n, pv, fv, t);
  if (rate === 0) return interest ? 0 : payment(rate, n, pv, fv, t);
  const l = Math.log1p(rate);
  const scaled = rate > 0;
  const remaining = n - k + 1;
  const first = k - 1;
  const factor = scaled ? -remaining : first;
  const r = coefficient(rate);
  const den = coefficient(scaled ? -Math.expm1(-n * l) : Math.expm1(n * l));
  const initial = coefficient(pv),
    final = coefficient(fv);
  if (!interest) {
    const exponent = (factor - t) * l;
    if (exponent < -680) {
      const quarter = coefficient(Math.exp(exponent / 4));
      return value(-(initial + final) * r * quarter ** 4n, den * unit ** 4n);
    }
    const weight = coefficient(Math.exp(exponent));
    return value(-(initial + final) * r * weight, den * unit);
  }
  const growth = coefficient(Math.exp(factor * l));
  const left = scaled
    ? coefficient(-Math.expm1(-remaining * l)) * unit
    : coefficient(Math.expm1(remaining * l)) * growth;
  const right = scaled
    ? coefficient(-Math.expm1(-first * l)) * growth
    : coefficient(Math.expm1(first * l)) * unit;
  return value((final * right - initial * left) * r, den * unit * (t ? r + unit : unit));
}

function logMagnitude(n: bigint) {
  const x = n < 0n ? -n : n;
  const shift = Math.max(0, x.toString(2).length - 53);
  return Math.log(Number(x >> BigInt(shift))) + shift * Math.LN2;
}

// ECMA-376 Part 1, 18.17.7.184. Subtract the period before dividing
// so the unpaid share survives even at the last few payments.
export function straightInterest(rate: number, per: number, n: number, pv: number) {
  const length = coefficient(n);
  return value(coefficient(pv) * coefficient(rate) * (coefficient(per) - length), length * unit);
}

// ECMA-376 Part 1, 18.17.7.270. A ratio close to one needs the
// difference. For very unequal amounts, the ratio itself can overflow.
export function compoundReturn(n: number, start: number, end: number) {
  const difference = (end - start) / start;
  const log = Math.abs(difference) < 0.5 ? Math.log1p(difference) : Math.log(end) - Math.log(start);
  return Math.expm1(log / n);
}

export function periods(rate: number, pmt: number, pv: number, fv: number, type: number) {
  const p = coefficient(pmt),
    v = coefficient(pv),
    f = coefficient(fv);
  if (rate === 0) return p === 0n ? NaN : ratio(-v - f, p);
  const r = coefficient(rate);
  const k = p * (type ? unit + r : unit);
  const num = k - f * r;
  const den = k + v * r;
  if (!num || !den || num < 0n !== den < 0n) return NaN;
  const change = ratio(num - den, den);
  if (Math.abs(change) <= 0.5) {
    if (change === 0 && num !== den) return ratio((-f - v) * unit, den) * (rate / Math.log1p(rate));
    return Math.log1p(change) / Math.log1p(rate);
  }
  const factor = ratio(num, den);
  const log =
    factor >= Number.MIN_VALUE * 2 ** 52 && Number.isFinite(factor)
      ? Math.log(factor)
      : logMagnitude(num) - logMagnitude(den);
  return log / Math.log1p(rate);
}
