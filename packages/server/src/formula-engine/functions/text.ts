/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The text group of the formula engine (design D5, task 6.3): the `&` operator (ECMA-376 Part 1,
// 18.17.2.2), CONCATENATE (18.17.7.46), LEN (18.17.7.193), LEFT (18.17.7.191), RIGHT
// (18.17.7.275), MID (18.17.7.210), UPPER (18.17.7.335), LOWER (18.17.7.203), and TRIM
// (18.17.7.329).
//
// - Text is counted in UTF-16 code units (design D3). A value converts to text by D3: an integer
//   below 10^15 is its digits, and every other number, and each logical value, gives
//   `text-conversion`.
// - Steps (design D6): each code unit that a text operation reads, writes, or compares is one
//   step, counted before the work. A conversion of a number writes its digits. `&` and
//   CONCATENATE write their result once; LEFT, RIGHT, and MID write the part that they take;
//   UPPER, LOWER, and TRIM read each code unit, then write their result. LEN reads no code unit.
//   The text of a cell result counts against the text cap of the run (`evaluateTree`).
// - Arguments stop the call as an operator's operands do (design D3): an unsupported argument
//   first, then the leftmost error, then the conversions from left to right. CONCATENATE stops as
//   the chain of `&` over its arguments does.
// - A count or a position takes its integer part: the measured record drops the fraction toward
//   zero (`LeftFraction`, `MidFraction`, design D5). A negative count, or a start below 1, is
//   #VALUE! before that (`LeftNegativeFraction`; 18.17.7.191, 18.17.7.210). A count past the end
//   takes the rest of the text, and a start past the end gives "" (`MidPastEnd`,
//   `MidStartPastEnd`). No loop or allocation takes its size from a count or a position:
//   `LEFT(A1,1E+300)` returns the text of A1.
// - UPPER and LOWER change ASCII text only; other text gives `text-locale` (design D5). TRIM
//   removes U+0020 only, as 18.17.7.329 states.
import {
  asciiUpper,
  errorValue,
  firstStop,
  isAsciiText,
  numberResult,
  toText,
  unsupported,
  type CalculatedValue,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../formula/formula-values';
import type { RunCounter } from '../engine-limits';
import type { StackValue } from '../evaluate';
import { eager, numberArg, ONE, type FunctionArg, type FunctionEntry } from './table';

/** A one-value argument as a function receives it. */
const one = (arg: FunctionArg | undefined) => arg as OperandValue | Unsupported;

/** A text of a value by design D3; a number writes its digits, one step each. */
export function textArg(value: OperandValue | Unsupported, counter: RunCounter): string | Stop {
  if (value.kind === 'unsupported') return value;
  return toText(value, counter);
}

/** Slice only after the actual length fits the budget, even for a count past the end. */
function segment(
  text: string,
  start: number,
  length: number,
  counter: RunCounter
): CalculatedValue {
  counter.step(length);
  return { kind: 'string', text: text.slice(start, start + length) };
}

/** The first unsupported argument, then the leftmost error, or undefined (design D3). */
function stopOf(args: readonly (OperandValue | Unsupported)[]): Stop | undefined {
  for (const arg of args) if (arg.kind === 'unsupported') return arg;
  for (const arg of args) if (arg.kind === 'error') return arg;
  return undefined;
}

/**
 * The `&` operator (18.17.2.2): each operand converts to text, the left one first, and the
 * result is written once. An unsupported operand comes first, then the left error.
 */
export function joinText(
  left: OperandValue | Unsupported,
  right: OperandValue | Unsupported,
  counter: RunCounter
): CalculatedValue | Unsupported {
  const stop = firstStop(left, right);
  if (stop) return stop;
  const a = textArg(left, counter);
  if (typeof a !== 'string') return a;
  const b = textArg(right, counter);
  if (typeof b !== 'string') return b;
  counter.step(a.length + b.length);
  return { kind: 'string', text: a + b };
}

/**
 * CONCATENATE: the value of `a&b&c` over its arguments, left to right, with one write of the
 * result. A stop of one `&` is the left operand of the next, so a later unsupported argument
 * still wins over an earlier error, as in the chain.
 */
function concatenate(args: readonly FunctionArg[], counter: RunCounter): StackValue {
  let left: OperandValue | Unsupported = one(args[0]);
  let parts: string[] | undefined;
  let total = 0;
  for (let i = 1; i < args.length; i += 1) {
    const right = one(args[i]);
    const stop = parts ? stopOf([right]) : firstStop(left, right);
    if (stop) {
      left = stop;
      parts = undefined;
      continue;
    }
    if (!parts) {
      const a = textArg(left, counter);
      if (typeof a !== 'string') {
        left = a;
        continue;
      }
      parts = [a];
      total = a.length;
    }
    const b = textArg(right, counter);
    if (typeof b !== 'string') {
      left = b;
      parts = undefined;
      continue;
    }
    parts.push(b);
    total += b.length;
  }
  if (parts) {
    counter.step(total);
    return { kind: 'string', text: parts.join('') };
  }
  return args.length === 1 ? wholeText(left, counter) : left;
}

/** One argument as text, written as the result of the call. */
function wholeText(value: OperandValue | Unsupported, counter: RunCounter): StackValue {
  const text = textArg(value, counter);
  if (typeof text !== 'string') return text;
  counter.step(text.length);
  return { kind: 'string', text };
}

/** A count or a position: its integer part, or #VALUE! below `least` (18.17.7.191). */
function countArg(
  value: OperandValue | Unsupported,
  least: number,
  counter: RunCounter
): number | Stop {
  const n = numberArg(value, counter);
  if (typeof n !== 'number') return n;
  return n < least ? errorValue('#VALUE!') : Math.trunc(n);
}

/** LEFT or RIGHT: the text, then the count, 1 when it is not given. */
function side(fromEnd: boolean): FunctionEntry {
  return eager(1, 2, ONE, (args, context) => {
    const values = args.map(one);
    const stop = stopOf(values);
    if (stop) return stop;
    const text = textArg(values[0]!, context.counter);
    if (typeof text !== 'string') return text;
    const count = values.length > 1 ? countArg(values[1]!, 0, context.counter) : 1;
    if (typeof count !== 'number') return count;
    const k = Math.min(count, text.length);
    return segment(text, fromEnd ? text.length - k : 0, k, context.counter);
  });
}

/** UPPER or LOWER of ASCII text: each code unit is read, then written. */
function caseChange(upper: boolean): FunctionEntry {
  return eager(1, 1, ONE, (args, context) => {
    const text = textArg(one(args[0]), context.counter);
    if (typeof text !== 'string') return text;
    context.counter.step(text.length);
    if (!isAsciiText(text)) return unsupported('text-locale');
    context.counter.step(text.length);
    return { kind: 'string', text: upper ? asciiUpper(text) : asciiLower(text) };
  });
}

/** The ASCII lower case of text: only `A` to `Z` change, as `asciiUpper` does the reverse. */
function asciiLower(text: string): string {
  let out = '';
  for (let i = 0; i < text.length; i += 1) {
    const c = text.charCodeAt(i);
    out += c >= 65 && c <= 90 ? String.fromCharCode(c + 32) : text[i];
  }
  return out;
}

/** The entries of the text group, by folded name. */
export const TEXT: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  [
    'CONCATENATE',
    eager(1, Number.POSITIVE_INFINITY, ONE, (args, context) => concatenate(args, context.counter)),
  ],
  [
    'LEN',
    eager(1, 1, ONE, (args, context) => {
      const text = textArg(one(args[0]), context.counter);
      return typeof text === 'string' ? numberResult(text.length) : text;
    }),
  ],
  ['LEFT', side(false)],
  ['RIGHT', side(true)],
  [
    'MID',
    eager(3, 3, ONE, (args, context) => {
      const values = args.map(one);
      const stop = stopOf(values);
      if (stop) return stop;
      const text = textArg(values[0]!, context.counter);
      if (typeof text !== 'string') return text;
      const start = countArg(values[1]!, 1, context.counter);
      if (typeof start !== 'number') return start;
      const count = countArg(values[2]!, 0, context.counter);
      if (typeof count !== 'number') return count;
      const from = Math.min(start - 1, text.length);
      return segment(text, from, Math.min(count, text.length - from), context.counter);
    }),
  ],
  ['UPPER', caseChange(true)],
  ['LOWER', caseChange(false)],
  [
    'TRIM',
    eager(1, 1, ONE, (args, context) => {
      const text = textArg(one(args[0]), context.counter);
      if (typeof text !== 'string') return text;
      // Read once. Reserve each word and its separator before taking the text. Compact
      // small words in blocks so a long input never keeps a separate string per word.
      context.counter.step(text.length);
      const blocks: string[] = [];
      const words: string[] = [];
      for (let at = 0; at < text.length;) {
        if (text.charCodeAt(at) === 32) {
          at += 1;
          continue;
        }
        const start = at;
        const space = text.indexOf(' ', start);
        const end = space < 0 ? text.length : space;
        const separator = words.length || blocks.length ? 1 : 0;
        context.counter.step(end - start + separator);
        words.push(text.slice(start, end));
        if (words.length === 256) {
          blocks.push(words.join(' '));
          words.length = 0;
        }
        at = end + 1;
      }
      if (words.length > 0) blocks.push(words.join(' '));
      return { kind: 'string', text: blocks.join(' ') };
    }),
  ],
]);
