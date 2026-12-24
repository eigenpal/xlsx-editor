/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// UNICHAR and UNICODE of the extra text family: extension names with no subclause in ECMA-376
// Part 1. They map a code point to its character and back. Unlike CHAR (18.17.7.35) and CODE
// (18.17.7.41), no character set of the platform takes part: text is UTF-16 code units (design
// D3), and a code point above U+FFFF is a surrogate pair. No property of a Unicode version, such
// as an assigned character or a case, is used.
//
// - UNICHAR takes a number by design D3. A fraction has no record: `function-not-calculated`.
//   A number below 1 or above U+10FFFF (1114111) is #VALUE!. A surrogate U+D800 to U+DFFF and a
//   noncharacter (U+FDD0 to U+FDEF, and the last two code points of each plane) have no record
//   either: `function-not-calculated`.
// - UNICODE takes a text by design D3 and gives the code point of its first character: a
//   surrogate pair gives the code point that it encodes. An empty text is #VALUE!. A surrogate
//   with no pair has no record: `function-not-calculated`.
// - Each parameter takes one value (`single`).
import { errorValue, numberResult } from '../../../formula/formula-values';
import { eager, MANY, type FunctionEntry } from '../../functions/table';
import { notCalculated, numberOf, textOf, written } from '../text/args';
import { firstStop, single } from './args';

/** The last code point that a surrogate pair of UTF-16 code units encodes. */
const MAX_CODE_POINT = 0x10ffff;

/** Whether a code point is a surrogate or a noncharacter. */
function unpaired(c: number): boolean {
  if (c >= 0xd800 && c <= 0xdfff) return true;
  if (c >= 0xfdd0 && c <= 0xfdef) return true;
  return (c & 0xfffe) === 0xfffe;
}

export const UNICHAR: FunctionEntry = eager(1, 1, MANY, (args, context) => {
  const NAME = 'UNICHAR';
  const arg = single(args[0]!, context, NAME);
  const stop = firstStop([arg]);
  if (stop) return stop;
  const n = numberOf(arg, context.counter);
  if (typeof n !== 'number') return n;
  if (!Number.isInteger(n)) return notCalculated(NAME);
  if (n < 1 || n > MAX_CODE_POINT) return errorValue('#VALUE!');
  if (unpaired(n)) return notCalculated(NAME);
  return written([String.fromCodePoint(n)], context.counter);
});

export const UNICODE: FunctionEntry = eager(1, 1, MANY, (args, context) => {
  const NAME = 'UNICODE';
  const arg = single(args[0]!, context, NAME);
  const stop = firstStop([arg]);
  if (stop) return stop;
  const text = textOf(arg, context.counter);
  if (typeof text !== 'string') return text;
  if (text.length === 0) return errorValue('#VALUE!');
  const high = text.charCodeAt(0);
  context.counter.step(1);
  if (high < 0xd800 || high > 0xdfff) return numberResult(high);
  if (high > 0xdbff || text.length < 2) return notCalculated(NAME);
  context.counter.step(1);
  const low = text.charCodeAt(1);
  if (low < 0xdc00 || low > 0xdfff) return notCalculated(NAME);
  return numberResult(0x10000 + ((high - 0xd800) << 10) + (low - 0xdc00));
});
