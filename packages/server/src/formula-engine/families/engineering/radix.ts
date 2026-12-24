/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The radix conversions of ECMA-376 Part 1: BIN2DEC (18.17.7.29), BIN2HEX (18.17.7.30), BIN2OCT
// (18.17.7.31), DEC2BIN (18.17.7.84), DEC2HEX (18.17.7.85), DEC2OCT (18.17.7.86), HEX2BIN
// (18.17.7.140), HEX2DEC (18.17.7.141), HEX2OCT (18.17.7.142), OCT2BIN (18.17.7.237), OCT2DEC
// (18.17.7.238) and OCT2HEX (18.17.7.239).
//
// - A binary, octal or hexadecimal number has at most 10 digits. Fewer digits have implied
//   leading zeros. The 10 digits are a two's complement: the left-most of 10, 30 or 40 bits is
//   the sign.
// - Each condition that a subclause states gives #NUM!.
// - A digits argument (`num-*-digits`) is truncated to an integer. With a negative number, the
//   subclauses ignore it, and a result has 10 digits.
// - Every read is bounded: a text reads at most 11 code units, and a number never sets a loop
//   bound or an allocation.
import { errorValue, numberResult, unsupported, type Stop } from '../../../formula/formula-values';
import type { RunCounter } from '../../engine-limits';
import { eager, ONE, type FunctionArg, type FunctionEntry } from '../../functions/table';
import { firstStopOf, isStopValue, notCalculated, numberOf, one } from './engineering-args';

/** A radix of a digit-string argument or result. */
export type Radix = 2 | 8 | 10 | 16;

/** The count of the digits of a two's complement number of each radix (2, 8 and 16). */
const DIGITS = 10;

/** The modulus of the 10-digit two's complement of a radix: 2^10, 2^30 or 2^40. */
const modulus = (radix: 2 | 8 | 16): number => radix ** DIGITS;

/** The value of one ASCII digit of `radix`, or -1. Hexadecimal digits are not case-sensitive. */
function digitValue(code: number, radix: 2 | 8 | 16): number {
  let value = -1;
  if (code >= 0x30 && code <= 0x39) value = code - 0x30;
  else if (code >= 0x41 && code <= 0x46) value = code - 0x41 + 10;
  else if (code >= 0x61 && code <= 0x66) value = code - 0x61 + 10;
  return value < radix ? value : -1;
}

/** The value of at most 10 digits of `radix`, or #NUM! (a digit outside the radix). */
function digitsValue(text: string, radix: 2 | 8 | 16): number | Stop {
  if (text.length > DIGITS) return errorValue('#NUM!');
  let value = 0;
  for (let i = 0; i < text.length; i += 1) {
    const digit = digitValue(text.charCodeAt(i), radix);
    if (digit < 0) return errorValue('#NUM!');
    value = value * radix + digit;
  }
  // The left-most of the 10 digits is the sign of the two's complement.
  const m = modulus(radix);
  return value >= m / 2 ? value - m : value;
}

/**
 * The value of a binary, octal or hexadecimal `number` argument. A text is read as its digits.
 * A text with no digits is 0, because each subclause implies leading zeros up to 10 digits, and
 * an empty value is that text, or the number 0 for a binary parameter. A number is read as its
 * decimal digits: a negative number or a number with a fraction has a character that is not a
 * digit in every locale, so it is #NUM!, and a number of 10^10 or more has more than 10 digits.
 * The binary parameter has the type number (18.17.7.29), so a
 * logical value is the digit 1 or 0 (`toNumber`). The octal and hexadecimal parameters have the
 * type text (18.17.7.141, 18.17.7.238), and the text of a logical value depends on the locale:
 * `text-conversion`.
 */
export function radixArg(arg: FunctionArg, radix: 2 | 8 | 16, counter: RunCounter): number | Stop {
  const value = one(arg);
  switch (value.kind) {
    case 'unsupported':
    case 'error':
      return value;
    case 'empty':
      return 0;
    case 'boolean':
      if (radix !== 2) return unsupported('text-conversion');
      return value.value ? 1 : 0;
    case 'number': {
      const n = value.value;
      if (n < 0 || !Number.isInteger(n) || n >= 1e10) return errorValue('#NUM!');
      const text = String(n);
      counter.step(text.length);
      return digitsValue(text, radix);
    }
    case 'string': {
      // A text of more than 10 code units is #NUM!: the read stops at the 11th code unit.
      counter.step(Math.min(value.text.length, DIGITS + 1));
      return digitsValue(value.text, radix);
    }
  }
}

/** A digits argument: omitted, an integer of 1 to 10 after truncation, or the value that stops. */
type Places = number | undefined;

/**
 * The digits argument, truncated to an integer. An omitted argument is `undefined`. The range
 * check waits for the sign of the number, because a negative number ignores this argument.
 */
function placesArg(arg: FunctionArg, counter: RunCounter): Places | Stop {
  if (arg === null) return undefined;
  const n = numberOf(arg, counter);
  return typeof n === 'number' ? Math.trunc(n) : n;
}

/**
 * The digits of `value` in `radix`, as a text result.
 *
 * - A value outside the range of a 10-digit two's complement is #NUM!. A decimal result has
 *   no such range: its value is in the range of its source.
 * - A decimal number with a fraction in that range is not calculated. The subclauses truncate the
 *   digits argument only (18.17.7.84 to 18.17.7.86), and state no rule for the number.
 * - A negative value has 10 digits and ignores `places` (each subclause). The subclauses do
 *   not say whether a digits argument outside 1 to 10 is still #NUM! when the number is
 *   negative. So such a call is not calculated.
 * - A non-negative value has the fewest digits, or `places` digits with leading zeros. A
 *   `places` below 1 or above 10 is #NUM!, and so is a value that needs more digits.
 */
function radixResult(
  name: string,
  value: number,
  radix: 2 | 8 | 16,
  places: Places,
  counter: RunCounter
) {
  const m = modulus(radix);
  if (value < -m / 2 || value > m / 2 - 1) return errorValue('#NUM!');
  if (!Number.isInteger(value)) return notCalculated(name);
  const valid = places === undefined || (places >= 1 && places <= DIGITS);
  if (value < 0) {
    if (!valid) return notCalculated(name);
    counter.step(DIGITS);
    return { kind: 'string' as const, text: (value + m).toString(radix).toUpperCase() };
  }
  if (!valid) return errorValue('#NUM!');
  const digits = value.toString(radix).toUpperCase();
  if (places !== undefined && digits.length > places) return errorValue('#NUM!');
  const text = places === undefined ? digits : digits.padStart(places, '0');
  counter.step(text.length);
  return { kind: 'string' as const, text };
}

/** An entry that converts from `from` to `to`. */
function conversion(name: string, from: Radix, to: Radix): FunctionEntry {
  const withPlaces = to !== 10;
  const entry = eager(1, withPlaces ? 2 : 1, ONE, (args, context) => {
    const stop = firstStopOf(args);
    if (stop) return stop;
    const value =
      from === 10 ? numberOf(args[0]!, context.counter) : radixArg(args[0]!, from, context.counter);
    if (isStopValue(value)) return value;
    if (to === 10) return numberResult(value);
    const places = placesArg(args[1] ?? null, context.counter);
    if (isStopValue(places)) return places;
    return radixResult(name, value, to, places, context.counter);
  });
  // An empty digits argument, as in `BIN2HEX("1111",)`, takes the default of an omitted one, as
  // the examples of ADDRESS (18.17.7.6) and LINEST (18.17.7.195) read an empty argument.
  return withPlaces ? { ...entry, empty: 1 } : entry;
}

/** The radix of each prefix of a conversion name. */
const RADIX: ReadonlyMap<string, Radix> = new Map([
  ['BIN', 2],
  ['OCT', 8],
  ['DEC', 10],
  ['HEX', 16],
]);

/** The twelve names of the radix conversions, from-radix first. */
export const RADIX_NAMES = [
  'BIN2DEC',
  'BIN2HEX',
  'BIN2OCT',
  'DEC2BIN',
  'DEC2HEX',
  'DEC2OCT',
  'HEX2BIN',
  'HEX2DEC',
  'HEX2OCT',
  'OCT2BIN',
  'OCT2DEC',
  'OCT2HEX',
] as const;

/** The entries of the radix conversions, by folded name. */
export function radixEntries(): ReadonlyMap<string, FunctionEntry> {
  return new Map(
    RADIX_NAMES.map((name) => {
      const from = RADIX.get(name.slice(0, 3))!;
      const to = RADIX.get(name.slice(4))!;
      return [name, conversion(name, from, to)] as const;
    })
  );
}
