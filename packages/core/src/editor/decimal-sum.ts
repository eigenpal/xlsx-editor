// The sum of cell numbers with no error of its own, and 0 for amounts that balance. DOM-free.
//
// A stored number (`x:v`, `ST_CellType` `n`, ECMA-376 Part 1, 18.18.11) is a binary fraction, so
// a plain addition of 4.35, 0.10 and -4.45 leaves -5.3E-16, not 0. The standard states no sum and
// no precision for it, so this file states the rule:
//
// - A number that 15 significant digits give back adds as that decimal number. An amount that a
//   person typed is such a number. An integer adds with all its digits.
// - Any other number adds as its full binary value, so no stored digit is lost.
// - The addition is exact, in big integers. The order of the numbers does not change the sum.
//
// Typed amounts that balance then give 0 with no tolerance. An amount from a formula does not: the
// result of 100/3 is not a third of 100, and 1000.1-996.55 is not 3.55. Such a number has 14 or
// more digits, and `errorOf` gives the most that its calculation probably changed it. When the sum
// is not more than those errors together, it can be only a calculation error. Two rules follow:
//
// - The sum is 0 only when it is also not more than half of the last decimal place that a total
//   shows. This limit is for the whole sum, whatever the count and the size of the numbers. So a
//   difference that the decimal places can show is never hidden.
// - A larger sum that can be only a calculation error stays, and it is `approximate`.
//
// A typed number with up to 15 digits is exact: it has no error. A number with more digits counts as
// computed, also in a cell with no formula. A small amount that is one of the numbers, such as
// 1E-12, stays in the sum.

import { toDecimal } from '../cascade/number-format/digits.ts';

/** The powers of ten to 10^15: each one is exact. */
const SCALES = Array.from({ length: 16 }, (_, i) => Number(`1e${i}`));
/** A number with fewer digits has no calculation error. */
const COMPUTED_DIGITS = 14;
/** A number with at most these decimal places is an amount, however many digits it has. */
const AMOUNT_PLACES = 4;
/** The error of a few operations, in units of the last binary digit that a number can hold. */
const STEPS = 16;
/** The largest error of one number, as a part of that number. Not for a rest: see `isRest`. */
const MAX_ERROR = 1e-9;
/**
 * The same limit for an error past `SMALL_ERROR`. An exact result such as 123456789.03125 also
 * ends in binary zeros, so a large number must not get a large error from them.
 */
const MAX_LARGE_ERROR = 1e-12;
const SMALL_ERROR = 5e-7;
/** The digits of an amount that a calculation error can follow. See `errorOf`. */
const AMOUNT_DIGITS = 9;

/** The integers of one count of decimal places, or of one binary exponent: `part + whole`. */
interface Digits {
  part: number;
  whole: bigint;
}

const view = new DataView(new ArrayBuffer(8));

/** The exponent of the last binary digit that a finite positive double of this size can hold. */
function lastExponent(abs: number): number {
  view.setFloat64(0, abs);
  return Math.max(1, view.getUint32(0) >>> 20) - 1075;
}

/** The value of the last bit that is set in a positive safe integer. */
function lastBit(integer: number): number {
  const low = integer >>> 0;
  if (low) return (low & -low) >>> 0;
  const high = integer / 2 ** 32;
  return ((high & -high) >>> 0) * 2 ** 32;
}

/**
 * Whether a computed number, as an integer of its last binary digits, is only what a subtraction
 * of equal amounts left, such as 5.55E-17 from 0.1+0.2-0.3: it has a few binary digits.
 */
const isRest = (integer: number): boolean => integer / lastBit(integer) < 2 ** 8;

/**
 * The most that a calculation probably changed the computed number `abs`, whose 15 digits are
 * `digits`: a few units of its last binary digit, or more when the number itself shows more.
 *
 * - A subtraction of two large numbers leaves zeros at the end of the binary number. The last
 *   digit that is set then shows the precision of the larger numbers.
 * - After more steps, those zeros are gone. But digits such as 103.348299999996 show an amount
 *   of few digits, and the distance from it.
 */
function errorOf(abs: number, digits: string): number {
  const unit = 2 ** lastExponent(abs);
  let error = STEPS * unit * lastBit(abs / unit);
  if (isRest(abs / unit)) return error;
  const next = digits.slice(AMOUNT_DIGITS, AMOUNT_DIGITS + 3).padEnd(3, '0');
  if (next === '000' || next === '999')
    error = Math.max(error, 2 * Math.abs(abs - Number(abs.toPrecision(AMOUNT_DIGITS))));
  return Math.min(error, MAX_ERROR * abs, Math.max(SMALL_ERROR, MAX_LARGE_ERROR * abs));
}

function put(sums: Map<number, Digits>, key: number, digits: number): void {
  let sum = sums.get(key);
  if (!sum) sums.set(key, (sum = { part: 0, whole: 0n }));
  const next = sum.part + digits;
  if (Number.isSafeInteger(next)) sum.part = next;
  else {
    sum.whole += BigInt(sum.part);
    sum.part = digits;
  }
}

/** The sum of a `DecimalSum`, as a total shows it. */
export interface Total {
  /**
   * The double nearest to the sum: 0, never -0, for numbers that balance, and an infinity past the
   * largest number. A sum that only passes the largest number on the way is not lost.
   */
  readonly sum: number;
  /** The sum is not 0, but it can be only the calculation error of the numbers. */
  readonly approximate: boolean;
}

/** An exact sum that knows the error of its numbers. Add finite numbers only. */
export class DecimalSum {
  /** By decimal places. A negative key counts zeros before the decimal point. */
  readonly #decimals = new Map<number, Digits>();
  /** The numbers that 15 digits do not give back, by the exponent of their last binary digit. */
  readonly #binaries = new Map<number, Digits>();
  readonly #values: number[] = [];
  /** The places that the next short number probably has: those of the last one. */
  #at = 0;
  #places = 0;
  /** The most decimal places of a number with no error, or -1 with none. */
  #typed = -1;
  /** The errors of the computed numbers together, and the largest last binary digit of one. */
  #error = 0;
  #unit = 0;

  /** The decimal places of the most precise number. */
  get places(): number {
    return this.#places;
  }

  /** Add `value`. A `typed` number is not the result of a formula. */
  add(value: number, typed = false): void {
    if (value === 0) return;
    this.#values.push(value);
    const scale = SCALES[this.#at]!;
    const digits = Math.round(value * scale);
    const exact = typed || this.#at <= AMOUNT_PLACES;
    const full = exact ? SCALES[15]! : SCALES[COMPUTED_DIGITS - 1]!;
    // The division gives the double nearest to the decimal number `digits / scale`. So an equal
    // result proves that the value is that number, however the multiplication was rounded.
    if (Math.abs(digits) < full && digits / scale === value) {
      put(this.#decimals, this.#at, digits);
      this.#typed = Math.max(this.#typed, this.#at);
    } else if (Number.isSafeInteger(value)) {
      put(this.#decimals, 0, value);
      this.#typed = Math.max(this.#typed, 0);
    } else this.#addLong(value, typed);
  }

  /** Add a number that the places of the last short number do not show. */
  #addLong(value: number, typed: boolean): void {
    const abs = Math.abs(value);
    const { digits, exp } = toDecimal(abs);
    const places = digits.length - exp;
    const sign = value < 0 ? -1 : 1;
    const decimal = Number(`${digits}e${-places}`) === abs;
    // The 16th digit of a double still has a meaning. The 17th only selects the double.
    this.#places = Math.max(this.#places, decimal ? places : 16 - exp);
    if (decimal) put(this.#decimals, places, sign * Number(digits));
    else {
      const last = lastExponent(abs);
      put(this.#binaries, last, (sign * abs) / 2 ** last);
    }
    // A typed number has at most 15 digits. More digits come from a calculation, also with no formula.
    if (decimal && (typed || digits.length < COMPUTED_DIGITS || places <= AMOUNT_PLACES)) {
      this.#typed = Math.max(this.#typed, places);
      if (places >= 0 && places < SCALES.length) this.#at = places;
    } else {
      this.#error += errorOf(abs, digits);
      this.#unit = Math.max(this.#unit, 2 ** lastExponent(abs));
    }
  }

  /** The total, for a text with at most `places` decimal places. */
  total(places: number): Total {
    const sum = this.#exact();
    if (sum === 0 || this.#unit === 0) return { sum, approximate: false };
    // A computed total of the typed numbers can lose one unit for each of them. It stays below
    // half of their last place, so it never marks a difference in one of them.
    const adding =
      this.#typed < 0
        ? 0
        : Math.min(this.#values.length * this.#unit, 0.4 * Number(`1e${-this.#typed}`));
    const error = this.#error + adding;
    if (Math.abs(sum) > error) return { sum, approximate: false };
    const hidden = Math.min(error, 0.5 * Number(`1e${-places}`));
    // With no number over the limit, nothing balances: the sum is as small as its numbers.
    if (Math.abs(sum) > hidden || this.#values.every((v) => Math.abs(v) <= hidden))
      return { sum, approximate: true };
    // The numbers balance. A small amount among them is not an error, so it is the sum, unless it
    // settles a difference of the others: the exact sum is then nearer to 0 than to that amount.
    const amounts = new DecimalSum();
    for (const v of this.#values) if (Math.abs(v) <= hidden && isAmount(v)) amounts.add(v);
    const small = amounts.#exact();
    const total = Math.abs(sum - small) <= Math.abs(sum) ? small : sum;
    return { sum: total, approximate: total !== 0 };
  }

  #exact(): number {
    const exponents = [...this.#binaries.keys()].sort((a, b) => b - a);
    let binary = 0n;
    let last = exponents[0] ?? 0;
    for (const at of exponents) {
      const { part, whole } = this.#binaries.get(at)!;
      binary = (binary << BigInt(last - at)) + whole + BigInt(part);
      last = at;
    }
    // `n / 2^k` is `n * 5^k / 10^k`, so both parts have one count of decimal places.
    const places = Math.max(0, -last, ...this.#decimals.keys());
    let total =
      last >= 0
        ? (binary << BigInt(last)) * 10n ** BigInt(places)
        : binary * 5n ** BigInt(-last) * 10n ** BigInt(places + last);
    for (const [at, { part, whole }] of this.#decimals)
      total += (whole + BigInt(part)) * 10n ** BigInt(places - at);
    return total === 0n ? 0 : Number(`${total}e-${places}`);
  }
}

/** Whether a small number is an amount of its own, typed or computed, and not a rest. */
function isAmount(value: number): boolean {
  const abs = Math.abs(value);
  const { digits, exp } = toDecimal(abs);
  if (digits.length < COMPUTED_DIGITS && Number(`${digits}e${exp - digits.length}`) === abs)
    return true;
  return !isRest(abs / 2 ** lastExponent(abs));
}
