/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The character calls of the scalar text family (server-workbook-calculation task 4.3): CHAR
// (ECMA-376 Part 1, 18.17.7.35), CODE (18.17.7.41), CLEAN (18.17.7.40), EXACT (18.17.7.112), T
// (18.17.7.315), PROPER (18.17.7.262), ASC (18.17.7.11) and JIS (18.17.7.187).
//
// - CHAR and CODE use the character set that 18.17.7.35 names for platforms other than the
//   Macintosh: ISO-8859-1, where each code is the code point of the same number. CHAR
//   drops the fraction of its code toward zero, as a count or a position does (`countOf`).
//   18.17.7.35 takes a code of 1 to 255 and states no result for another one, so each code
//   below 1 or above 255 is `function-not-calculated`. CODE of a character
//   above U+00FF has no ISO-8859-1 code: `text-locale`. CODE of "" is #VALUE!, as 18.17.7.41
//   states.
// - CLEAN removes U+0000 to U+001F, as 18.17.7.40 states; every other character stays.
// - EXACT compares code units with case (18.17.7.112).
// - T gives a text value and "" for every other value, with no conversion (18.17.7.315).
// - PROPER changes ASCII letters only: a letter after a character that is not a letter takes the
//   upper case, and every other letter the lower case (18.17.7.262). Other text gives
//   `text-locale`, as UPPER and LOWER do (design D5).
// - ASC writes each full-width form U+FF01 to U+FF5E as its ASCII character U+0021 to U+007E
//   (18.17.7.11; the Halfwidth and Fullwidth Forms block keeps the order of ASCII).
// - JIS writes each half-width English letter as its full-width form (18.17.7.187). The argument
//   table of that subclause converts nothing in a text with no such letter and no half-width
//   katakana, so "12" and "~!" stay as they are. For a digit, a space or a punctuation mark
//   beside a letter, it gives no result: its description converts "letters", and the table only
//   says when nothing changes. Such a text, for example "A1", is `function-not-calculated`.
// - For ASC and JIS, other text outside ASCII needs a double-byte locale: `text-locale`.
import { booleanValue, errorValue, numberResult } from '../../../formula/formula-values';
import type { RunCounter } from '../../engine-limits';
import type { StackValue } from '../../evaluate';
import { eager, ONE, type FunctionEntry } from '../../functions/table';
import {
  isAscii,
  notCalculated,
  numberOf,
  ones,
  stopOf,
  textLocale,
  textOf,
  written,
  type Arg,
} from './args';

/** The one text argument of a call, read: each code unit is one step. */
function readOne(arg: Arg, counter: RunCounter): string | StackValue {
  const text = textOf(arg, counter);
  if (typeof text !== 'string') return text;
  counter.step(text.length);
  return text;
}

/** An entry of one text argument: read it, then map it to the result or a stop. */
function mapText(map: (text: string, counter: RunCounter) => StackValue): FunctionEntry {
  return eager(1, 1, ONE, (args, context) => {
    const text = readOne(ones(args)[0]!, context.counter);
    return typeof text === 'string' ? map(text, context.counter) : text;
  });
}

const CHAR = eager(1, 1, ONE, (args, context) => {
  const n = numberOf(ones(args)[0]!, context.counter);
  if (typeof n !== 'number') return n;
  const code = Math.trunc(n);
  if (code < 1 || code > 255) return notCalculated('CHAR');
  return written([String.fromCharCode(code)], context.counter);
});

const CODE = mapText((text) => {
  if (text.length === 0) return errorValue('#VALUE!');
  const code = text.charCodeAt(0);
  return code <= 255 ? numberResult(code) : textLocale();
});

const CLEAN = mapText((text, counter) => {
  // Keep each run of other code units whole: no string per code unit.
  const parts: string[] = [];
  let start = 0;
  for (let i = 0; i < text.length; i += 1) {
    if (text.charCodeAt(i) > 0x1f) continue;
    if (i > start) parts.push(text.slice(start, i));
    start = i + 1;
  }
  if (start < text.length) parts.push(start === 0 ? text : text.slice(start));
  return written(parts.length > 0 ? parts : [''], counter);
});

const EXACT = eager(2, 2, ONE, (args, context) => {
  const values = ones(args);
  const stop = stopOf(values);
  if (stop) return stop;
  const a = textOf(values[0]!, context.counter);
  if (typeof a !== 'string') return a;
  const b = textOf(values[1]!, context.counter);
  if (typeof b !== 'string') return b;
  if (a.length !== b.length) return booleanValue(false);
  context.counter.step(a.length);
  return booleanValue(a === b);
});

const T = eager(1, 1, ONE, (args, context) => {
  const value = ones(args)[0]!;
  if (value === null) return written([''], context.counter);
  if (value.kind === 'unsupported' || value.kind === 'error') return value;
  return written([value.kind === 'string' ? value.text : ''], context.counter);
});

const isLetter = (c: number) => (c >= 65 && c <= 90) || (c >= 97 && c <= 122);

const PROPER = mapText((text, counter) => {
  if (!isAscii(text)) return textLocale();
  counter.step(text.length);
  let out = '';
  let afterLetter = false;
  for (let i = 0; i < text.length; i += 1) {
    const c = text.charCodeAt(i);
    if (!isLetter(c)) {
      afterLetter = false;
      out += text[i];
      continue;
    }
    const upper = c <= 90;
    const wantUpper = !afterLetter;
    out += upper === wantUpper ? text[i] : String.fromCharCode(wantUpper ? c - 32 : c + 32);
    afterLetter = true;
  }
  return { kind: 'string', text: out };
});

/** The full-width forms of ASCII U+0021 to U+007E: U+FF01 to U+FF5E (offset 0xFEE0). */
const WIDE = 0xfee0;

const JIS = mapText((text, counter) => {
  let letters = false;
  let others = false;
  for (let i = 0; i < text.length; i += 1) {
    const c = text.charCodeAt(i);
    if (c > 127 && !(c >= 0xff01 && c <= 0xff5e)) return textLocale();
    if (isLetter(c)) letters = true;
    else if (c <= 127) others = true;
  }
  if (!letters) return { kind: 'string', text };
  if (others) return notCalculated('JIS');
  counter.step(text.length);
  let out = '';
  for (let i = 0; i < text.length; i += 1) {
    const c = text.charCodeAt(i);
    out += isLetter(c) ? String.fromCharCode(c + WIDE) : text[i];
  }
  return { kind: 'string', text: out };
});

const ASC = mapText((text, counter) => {
  for (let i = 0; i < text.length; i += 1) {
    const c = text.charCodeAt(i);
    if (c > 127 && !(c >= 0xff01 && c <= 0xff5e)) return textLocale();
  }
  counter.step(text.length);
  let out = '';
  for (let i = 0; i < text.length; i += 1) {
    const c = text.charCodeAt(i);
    out += c >= 0xff01 && c <= 0xff5e ? String.fromCharCode(c - WIDE) : text[i];
  }
  return { kind: 'string', text: out };
});

/** The character entries, by folded name. */
export const CHARACTER_ENTRIES: readonly (readonly [string, FunctionEntry])[] = [
  ['ASC', ASC],
  ['CHAR', CHAR],
  ['CLEAN', CLEAN],
  ['CODE', CODE],
  ['EXACT', EXACT],
  ['JIS', JIS],
  ['PROPER', PROPER],
  ['T', T],
];
