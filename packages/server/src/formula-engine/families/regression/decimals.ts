/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Counts that a decimal decides: the points that TRIMMEAN excludes (ECMA-376 Part 1,
// 18.17.7.330), the integers of PERMUT (18.17.7.250), and the total of the probabilities of
// PROB (18.17.7.260). The standard states each rule for exact numbers, and a stored number is a
// double (18.17.5.2).
//
// A number of at most 15 significant digits is the decimal that a user reads: 0.58 of 100
// points is 58 points, although the double of 0.58 is below 0.58. A number that needs more
// digits, such as 1-0.8 or 4.35*100, usually carries the rounding of an earlier operation. A
// count from it is definite only when that rounding cannot change it. Otherwise the caller
// refuses the call.
import { coefficient, rounded } from '../reductions/binary';

/** `x` in its decimal form at 15 significant digits. */
const decimal15 = (x: number): number =>
  Number.isFinite(x) && x !== 0 ? Number(x.toPrecision(15)) : x;

/**
 * The integer part of `x`, or undefined when the shortest decimal of `x` and its decimal at 15
 * significant digits give different ones.
 */
export function integerPart(x: number): number | undefined {
  const whole = Math.trunc(x);
  return Number.isInteger(x) || whole === Math.trunc(decimal15(x)) ? whole : undefined;
}

/** The coefficient of the shortest decimal of a positive number, and its power of ten. */
function shortest(x: number): { readonly digits: bigint; readonly power: number } {
  const [mantissa, power] = x.toExponential().split('e') as [string, string];
  const digits = mantissa.replace('.', '');
  return { digits: BigInt(digits), power: Number(power) - digits.length + 1 };
}

/** The integer part of `n * digits * 10^power / 2`, for a power that is not positive. */
const half = (n: number, digits: bigint, power: number): bigint =>
  (BigInt(n) * digits) / (2n * 10n ** BigInt(-power));

/**
 * The points that TRIMMEAN excludes from each end of `n` points: half of `n * percent`, rounded
 * down (18.17.7.330), for a percent of 0 or more and below 1. It is undefined when the rounding
 * of the percent can change the count: the 15-digit decimal gives another count, or so does a
 * percent that is higher by half a unit of its 15th digit. The second test finds a percent with
 * no short decimal, such as 2/7 of 7 points. It applies to every percent, because the double of a
 * quotient such as 82/194 can also be the double of a decimal of 15 digits.
 */
export function excludedFromEachEnd(n: number, percent: number): number | undefined {
  if (percent === 0) return 0;
  const { digits, power } = shortest(percent);
  const count = half(n, digits, power);
  // Write the percent with 16 digits or more. Then 5 units of the 16th digit are an integer.
  const length = digits.toString().length;
  const added = Math.max(0, 16 - length);
  const higher = digits * 10n ** BigInt(added) + 5n * 10n ** BigInt(length + added - 16);
  const short = decimal15(percent);
  if (short >= 1 || half(n, higher, power - added) !== count) return undefined;
  const other = shortest(short);
  return half(n, other.digits, other.power) === count ? Number(count) : undefined;
}

/** The distance from a positive double to the next one, in units of 2^-1074. */
function spacing(x: number): bigint {
  const view = new DataView(new ArrayBuffer(8));
  view.setFloat64(0, x);
  const exponent = view.getBigUint64(0) >> 52n;
  return exponent === 0n ? 1n : 1n << (exponent - 1n);
}

const ONE = 1n << 1074n;

/**
 * Whether positive probabilities add to 1 (18.17.7.260): `yes`, `no`, or `unclear`. Each double
 * stands for every number that rounds to it, so the total is an interval around the exact sum of
 * the doubles. An interval that holds 1 is `yes`: 0.35, 0.57 and 0.08 do, and so do 49 times
 * 1/49. A sum outside the interval that is still 1 at 15 significant digits is `unclear`: the
 * probabilities can carry the rounding of an earlier operation.
 */
export function addToOne(probabilities: readonly number[]): 'yes' | 'no' | 'unclear' {
  let total = 0n;
  let width = 0n;
  for (const p of probabilities) {
    total += coefficient(p);
    width += spacing(p);
  }
  // Each double stands for half a spacing on each side.
  const distance = total > ONE ? total - ONE : ONE - total;
  if (2n * distance <= width) return 'yes';
  return decimal15(rounded(total)) === 1 ? 'unclear' : 'no';
}
