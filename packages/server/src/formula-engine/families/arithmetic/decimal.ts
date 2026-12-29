/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Exact decimal division for the rounding and division calls (server-workbook-calculation task 4.3).
//
// - A number reads as its shortest decimal text, which `x:v` stores (design D3 of
//   `workbook-formulas`). So 0.35 divided by 0.01 is 35 with no remainder, although neither double
//   is that decimal. The examples of ECMA-376 Part 1, 18.17.7.33 and 18.17.7.125 need this reading:
//   1.5 is a multiple of 0.1. An integer of a magnitude of 2^53 or more reads as the integer that
//   its double holds (18.17.5.2), unless a decimal of 15 significant digits names it.
// - The division is exact, in `bigint`. A quotient of doubles can round across an integer, and
//   then the remainder has the wrong sign or passes the divisor.
// - An operand that needs more than 15 significant digits, such as the sum 0.1+0.2, usually carries
//   the rounding of an earlier operation. No subclause and no committed case says which multiple
//   it then takes: design D3 gives the 15-digit reading to ROUND only. So a call is refused when
//   its result can depend on that rounding, in one of two ways:
//   - the division of the 15-digit readings of both operands selects another multiple; or
//   - `near`: x lies within half a unit of its 15th digit from the place where the result changes.
//     This finds a step with no short decimal, such as `QUOTIENT(5,5/3)`, where both readings are
//     just below 3.
//
// The double range bounds each operand (18.17.5.4), so an aligned integer has less than 700 digits.
import { errorValue, numberResult } from '../../../formula/formula-values';
import { decimal15 } from '../integer-part';
import { EXACT, refuse } from './args';

/** The decimal `coefficient * 10^exponent`. */
export interface Decimal {
  readonly coefficient: bigint;
  readonly exponent: number;
}

/**
 * The two readings of a number. They are one object when 15 significant digits, or an integer,
 * name the number with no rounding.
 */
export interface Readings {
  readonly exact: Decimal;
  readonly rounded: Decimal;
}

/** The decimal of the shortest text of a finite number. */
function shortest(x: number): Decimal {
  const [mantissa, power] = x.toExponential().split('e') as [string, string];
  const point = mantissa.indexOf('.');
  const places = point < 0 ? 0 : mantissa.length - point - 1;
  return { coefficient: BigInt(mantissa.replace('.', '')), exponent: Number(power) - places };
}

/** One decimal for both readings. */
export function settled(coefficient: bigint, exponent: number): Readings {
  const exact = { coefficient, exponent };
  return { exact, rounded: exact };
}

/** The readings of a finite number (see the header). */
export function readingsOf(x: number): Readings {
  const short = decimal15(x);
  if (Number.isSafeInteger(x) || (Number.isInteger(x) && short !== x)) return settled(BigInt(x), 0);
  const exact = shortest(x);
  return { exact, rounded: short === x ? exact : shortest(short) };
}

/** The nearest double of a decimal; it is not finite past the double range. */
export const doubleOf = (coefficient: bigint, exponent: number): number =>
  Number(`${coefficient}e${exponent}`);

const abs = (n: bigint) => (n < 0n ? -n : n);

/** The exact division of the magnitudes of two decimals. */
interface Ratio {
  readonly quotient: bigint;
  /** The remainder and the divisor, both as integers times 10^exponent. */
  readonly remainder: bigint;
  readonly divisor: bigint;
  readonly exponent: number;
}

function ratio(a: Decimal, b: Decimal): Ratio {
  const exponent = Math.min(a.exponent, b.exponent);
  const dividend = abs(a.coefficient) * 10n ** BigInt(a.exponent - exponent);
  const divisor = abs(b.coefficient) * 10n ** BigInt(b.exponent - exponent);
  return { quotient: dividend / divisor, remainder: dividend % divisor, divisor, exponent };
}

/** The division of the exact readings, with what decides whether its result is definite. */
export interface Division extends Ratio {
  /** The division of the 15-digit readings. It is this division when both operands have one. */
  readonly rounded: Ratio;
  /** Whether a distance, doubled, is at most one unit of the 15th digit of x. */
  near(doubled: bigint): boolean;
}

/** Divide the magnitudes of a finite nonzero x and a nonzero divisor. */
export function divide(x: number, by: Readings): Division {
  const a = readingsOf(x);
  const exact = ratio(a.exact, by.exact);
  if (a.exact === a.rounded && by.exact === by.rounded)
    return { ...exact, rounded: exact, near: () => false };
  // The place of the 15th significant digit of x, on the scale of the exact division.
  const place = Number(x.toExponential(14).split('e')[1]) - 14 - exact.exponent;
  const unit = place < 0 ? 0n : 10n ** BigInt(place);
  return {
    ...exact,
    rounded: ratio(a.rounded, by.rounded),
    near: (doubled) => doubled <= unit,
  };
}

/** The direction of a rounding: toward zero, away from zero, or half away from zero. */
export type Direction = 'down' | 'up' | 'nearest';

/** The multiple of the divisor that a rounding selects. */
function multiple({ quotient, remainder, divisor }: Ratio, direction: Direction): bigint {
  const up =
    direction === 'up' ? remainder > 0n : direction === 'nearest' && remainder * 2n >= divisor;
  return quotient + (up ? 1n : 0n);
}

/**
 * A nonzero x at a multiple of a nonzero step, with the sign of x. It is refused when the multiple
 * can depend on the rounding of an operand (see the header). An x that is a multiple of the step
 * in both readings stays as it is.
 */
export function roundTo(name: string, x: number, step: Readings, direction: Direction) {
  const division = divide(x, step);
  const { remainder, divisor, exponent, rounded, near } = division;
  if (remainder === 0n) return rounded.remainder === 0n ? numberResult(x) : refuse(name);
  const selected = multiple(division, direction);
  if (selected !== multiple(rounded, direction)) return refuse(name);
  // Twice the distance to the place where the result changes. That place belongs to the higher
  // multiple for `down` and `nearest`, so only an x below it is in doubt. For `up` it belongs to
  // the lower multiple, so only an x above it is.
  const doubled =
    direction === 'up'
      ? remainder * 2n
      : direction === 'down'
        ? (divisor - remainder) * 2n
        : divisor - remainder * 2n;
  if (doubled > 0n && near(doubled)) return refuse(name);
  const value = doubleOf(selected * divisor, exponent);
  return numberResult(x < 0 ? -value : value);
}

/** Whether x is an integer of 2^53 or more whose decimal and double name different integers. */
function split(x: number): boolean {
  if (!Number.isInteger(x) || Number.isSafeInteger(x)) return false;
  const { coefficient, exponent } = readingsOf(x).exact;
  return coefficient * 10n ** BigInt(Math.max(exponent, 0)) !== BigInt(x);
}

/**
 * The remainder of a finite x and a nonzero y, with the sign of y: 0, or a magnitude below that of
 * y (ECMA-376 Part 1, 18.17.7.218). It is refused when the readings of an operand disagree, when
 * no double holds the remainder inside that bound, and for a quotient of 2^53 or more.
 */
export function modulo(x: number, y: number) {
  if (x === 0) return numberResult(0);
  if (Math.abs(x / y) >= EXACT) return refuse('MOD');
  if (Math.abs(x) >= Math.abs(y) && (split(x) || split(y))) return refuse('MOD');
  const { quotient, remainder, divisor, exponent, rounded, near } = divide(x, readingsOf(y));
  if (quotient !== rounded.quotient || (remainder === 0n) !== (rounded.remainder === 0n))
    return refuse('MOD');
  if (remainder === 0n) return numberResult(0);
  const other = divisor - remainder;
  if (near((remainder < other ? remainder : other) * 2n)) return refuse('MOD');
  const value = doubleOf(x > 0 === y > 0 ? remainder : other, exponent);
  if (value === 0 || value >= Math.abs(y)) return refuse('MOD');
  return numberResult(y < 0 ? -value : value);
}

/**
 * The integer portion of the division of a finite n by a nonzero d (18.17.7.265). It is refused
 * when that integer can depend on the rounding of an operand.
 */
export function integerQuotient(n: number, d: number) {
  if (n === 0) return numberResult(0);
  const { quotient, remainder, divisor, rounded, near } = divide(n, readingsOf(d));
  if (quotient !== rounded.quotient) return refuse('QUOTIENT');
  // A quotient just below an integer can be that integer.
  if (remainder !== 0n && near((divisor - remainder) * 2n)) return refuse('QUOTIENT');
  const value = Number(quotient);
  return Number.isFinite(value)
    ? numberResult(n > 0 === d > 0 ? value : -value)
    : errorValue('#NUM!');
}
