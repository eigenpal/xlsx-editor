/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.5.4, 18.17.7.98, 18.17.7.99, 18.17.7.102,
// 18.17.7.103 and 18.17.7.309 to 18.17.7.313. A finite double is an
// integer multiple of 2^-1074. A sum of products needs at most 2098 bits
// per factor plus the bits in the term count. The caller charges for
// wider products. Keep these integers inside the calculation only.
const FRACTION = 1n << 52n;
const UNIT = 1074;

/** The integer coefficient of a finite input, in units of 2^-1074. */
export function coefficient(x: number): bigint {
  if (Number.isInteger(x)) return BigInt(x) << 1074n;
  const view = new DataView(new ArrayBuffer(8));
  view.setFloat64(0, Math.abs(x));
  const bits = view.getBigUint64(0);
  const exponent = bits >> 52n;
  const fraction = bits & (FRACTION - 1n);
  const n = exponent === 0n ? fraction : (FRACTION + fraction) << (exponent - 1n);
  return x < 0 ? -n : n;
}

/** Floor of log2(a / b) for strictly positive integers, without floating point division. */
function power(a: bigint, b: bigint): number {
  const e = a.toString(2).length - b.toString(2).length;
  return (e >= 0 ? a < b << BigInt(e) : a << BigInt(-e) < b) ? e - 1 : e;
}

/**
 * Round once to nearest, with ties to even. The denominator includes the spacing of
 * adjacent doubles at the result. That spacing never falls below one subnormal unit.
 */
export function rounded(total: bigint, divisor = 1n, units = UNIT): number {
  if (total === 0n) return 0;
  const n = total < 0 ? -total : total;
  const bits = Math.max(units - UNIT, power(n, divisor) - 52);
  const d = divisor << BigInt(bits);
  let q = n / d;
  const twice = (n % d) * 2n;
  if (twice > d || (twice === d && q & 1n)) q += 1n;
  return Number(total < 0 ? -q : q) * 2 ** (bits - units);
}

/** Divide two sums or products with the same binary scale. Round only the final ratio. */
export function ratio(n: bigint, d: bigint): number {
  if (d < 0n) return rounded(-n << BigInt(UNIT), -d);
  return rounded(n << BigInt(UNIT), d);
}

/** Round a square root directly. Squaring the result first can underflow or overflow. */
export function deviation(n: bigint, divisor: bigint): number {
  if (n === 0n) return 0;
  const bits = Math.max(0, Math.floor(power(n, divisor) / 2) - 52);
  const d = divisor << BigInt(bits * 2);
  const square = n / d;
  // The scaled root fits in 53 bits. Check its estimate and midpoint with integers.
  let q = BigInt(Math.floor(Math.sqrt(Number(square))));
  if (q * q > square) q -= 1n;
  else if ((q + 1n) * (q + 1n) <= square) q += 1n;
  const mid = 2n * q + 1n;
  const difference = 4n * n - mid * mid * d;
  if (difference > 0 || (difference === 0n && q & 1n)) q += 1n;
  return Number(q) * 2 ** (bits - UNIT);
}

/** Root of a dimensionless ratio of squared deviations. */
export function rootRatio(numerator: bigint, denominator: bigint): number {
  return deviation(numerator << 2148n, denominator);
}

/** The caller checks the sample size and counts one additional step for each square. */
export class Moments {
  private total = 0n;
  private squares = 0n;
  count = 0;

  add(x: number, square: boolean) {
    this.addUnits(coefficient(x), square);
  }

  // A paired difference can exceed the range of a single number.
  // ECMA-376 Part 1, 18.17.7.333. Keep the inputs in the same units.
  addUnits(n: bigint, square: boolean) {
    this.count++;
    this.total += n;
    if (square) this.squares += n * n;
  }

  sum() {
    return rounded(this.total);
  }

  mean() {
    return rounded(this.total, BigInt(this.count));
  }

  // ECMA-376 Part 1, 18.17.7.128, 18.17.7.333 and 18.17.7.356.
  // These totals let a test divide before rounding a mean or a variance.
  get units() {
    return this.total;
  }

  get centered() {
    return BigInt(this.count) * this.squares - this.total * this.total;
  }

  spread(sample: boolean, root: boolean) {
    const n = BigInt(this.count);
    const numerator = this.centered;
    const divisor = n * (sample ? n - 1n : n);
    return root ? deviation(numerator, divisor) : rounded(numerator, divisor, UNIT * 2);
  }
}

/** A sum of products of the same number of factors. */
export function productSum(total: bigint, factors = 2): number {
  return rounded(total, 1n, UNIT * factors);
}
