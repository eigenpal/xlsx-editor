/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The numeral conversions of the additional math family: ARABIC, BASE and DECIMAL. See
// writer-engineering-extensions.test.ts.
// Each entry calculates only the part that the positional and Roman
// notations fix, and refuses the rest (`function-not-calculated`):
//
// - BASE(number, radix[, min-length]): the digits of a whole number from 0 to 2^53 - 1 in a whole
//   radix from 2 to 36, padded on the left with zeros to a whole min-length from 0 to 255. A digit
//   of 10 or more needs a letter, and no subclause gives the case of that letter: refused. So are
//   a fraction (no subclause says that it is truncated), a negative value and a longer padding,
//   which would allocate from a value.
// - DECIMAL(text, radix): the value of a text of ASCII digits 0 to 9 in a whole radix from 2 to
//   36, each digit below the radix, below 2^53. An empty text, a sign, a space, a prefix, a
//   letter digit and a text longer than 255 code units are refused. A number in the place of the
//   text converts first (`textOf`), so 101 reads as "101".
// - ARABIC(text): the value of an upper-case Roman numeral in the classic form, from I to
//   MMMCMXCIX (1 to 3999): the form that ROMAN gives with form 0 (18.17.7.277). Lower case, other
//   forms such as IIII or IC, an empty text and every other text are refused.
//
// Each text counts its code units on the run counter when it is read (`textOf`), and each digit
// or letter of a result counts one step before it is written. No loop runs past 255 code units,
// and no allocation takes its size from a number.
import { type StackValue } from '../../evaluate';
import { numberResult } from '../../../formula/formula-values';
import { eager, ONE, type FunctionEntry } from '../../functions/table';
import { EXACT, numeric, refuse, stopOf } from '../arithmetic/args';
import { numberOf, textOf } from '../engineering/engineering-args';

/** The longest padding of BASE, and the longest text of DECIMAL. */
export const MAX_NUMERAL_LENGTH = 255;

const isRadix = (r: number) => Number.isInteger(r) && r >= 2 && r <= 36;

/** BASE: the digits of a whole number in a radix, with zeros on the left. */
const BASE = numeric(2, 3, ([number, radix, length = 0], context): StackValue => {
  const n = number!;
  const r = radix!;
  if (!Number.isInteger(n) || n < 0 || n >= EXACT) return refuse('BASE');
  if (!isRadix(r)) return refuse('BASE');
  if (!Number.isInteger(length) || length < 0 || length > MAX_NUMERAL_LENGTH) return refuse('BASE');
  // At most 53 digits: 2^53 - 1 in radix 2.
  const digits = n.toString(r);
  if (/[a-z]/.test(digits)) return refuse('BASE');
  const text = digits.length < length ? '0'.repeat(length - digits.length) + digits : digits;
  context.counter.step(text.length);
  return { kind: 'string', text };
});

/** DECIMAL: the value of a text of decimal digits in a radix. */
const DECIMAL = eager(2, 2, ONE, (args, context): StackValue => {
  const stop = stopOf(args);
  if (stop) return stop;
  const text = textOf(args[0]!, context.counter);
  if (typeof text !== 'string') return text;
  const r = numberOf(args[1]!, context.counter);
  if (typeof r !== 'number') return r;
  if (!isRadix(r) || text.length === 0 || text.length > MAX_NUMERAL_LENGTH)
    return refuse('DECIMAL');
  let value = 0;
  for (let i = 0; i < text.length; i += 1) {
    const digit = text.charCodeAt(i) - 0x30;
    if (digit < 0 || digit > 9 || digit >= r) return refuse('DECIMAL');
    value = value * r + digit;
    if (value >= EXACT) return refuse('DECIMAL');
  }
  return numberResult(value);
});

/** The classic Roman pairs, largest first: the form 0 of ROMAN (18.17.7.277). */
const ROMAN_PAIRS: readonly (readonly [number, string])[] = [
  [1000, 'M'],
  [900, 'CM'],
  [500, 'D'],
  [400, 'CD'],
  [100, 'C'],
  [90, 'XC'],
  [50, 'L'],
  [40, 'XL'],
  [10, 'X'],
  [9, 'IX'],
  [5, 'V'],
  [4, 'IV'],
  [1, 'I'],
];
/** The longest classic numeral up to 3999: MMMDCCCLXXXVIII. */
const LONGEST_ROMAN = 15;

/** The classic numeral of 1 to 3999. */
function classic(n: number): string {
  let rest = n;
  let text = '';
  for (const [value, letters] of ROMAN_PAIRS)
    while (rest >= value) {
      text += letters;
      rest -= value;
    }
  return text;
}

/** ARABIC: the value of a classic upper-case Roman numeral. */
const ARABIC = eager(1, 1, ONE, (args, context): StackValue => {
  const stop = stopOf(args);
  if (stop) return stop;
  const text = textOf(args[0]!, context.counter);
  if (typeof text !== 'string') return text;
  if (text.length === 0 || text.length > LONGEST_ROMAN) return refuse('ARABIC');
  // Read greedily; the text is classic only when the classic numeral of its value is the text.
  let value = 0;
  let at = 0;
  for (const [pair, letters] of ROMAN_PAIRS)
    while (at < text.length && text.startsWith(letters, at)) {
      context.counter.step(letters.length);
      value += pair;
      at += letters.length;
    }
  if (at !== text.length || value < 1 || value > 3999) return refuse('ARABIC');
  context.counter.step(LONGEST_ROMAN);
  return classic(value) === text ? numberResult(value) : refuse('ARABIC');
});

/** The entries of the numeral conversions, by folded name. */
export const NUMERALS: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  ['ARABIC', ARABIC],
  ['BASE', BASE],
  ['DECIMAL', DECIMAL],
]);
