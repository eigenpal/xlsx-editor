/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The string calls of the scalar text family (server-workbook-calculation task 4.3): LENB
// (ECMA-376 Part 1, 18.17.7.194), LEFTB (18.17.7.192), RIGHTB (18.17.7.276), MIDB (18.17.7.211),
// FIND (18.17.7.119), FINDB (18.17.7.120), SEARCH (18.17.7.285), SEARCHB (18.17.7.286), REPLACE
// (18.17.7.272), REPLACEB (18.17.7.273), REPT (18.17.7.274) and SUBSTITUTE (18.17.7.304).
//
// - Positions and counts are UTF-16 code units, as LEN counts them (design D3).
// - The byte calls count one byte for each character, as the examples of their subclauses assume
//   ("Assuming 1-byte characters"). Only ASCII text has one byte for each character in every
//   character set, so these calls take ASCII text, and other text gives `text-locale`. REPLACEB
//   counts the bytes of `string-1` only.
// - A count, a position or an occurrence drops its fraction toward zero, and the bound of the
//   subclause is compared first (`countOf`).
// - A written empty optional argument, such as the second one of `LEFTB("abcdef",)`, is 0
//   (`args.ts`): no byte for LEFTB and RIGHTB, and #VALUE! for the start of FIND, FINDB, SEARCH
//   and SEARCHB and for the occurrence of SUBSTITUTE.
// - FIND and SEARCH find an empty `string-1` in any `string-2`, also an empty one, at `start-pos`,
//   or at 1 when it is omitted (18.17.7.119, 18.17.7.285). An omitted `start-pos` is 1, so a
//   given 1 has the same result. They give #VALUE! for a `start-pos` outside `string-2`. SEARCH
//   compares ASCII text without case, so other text gives `text-locale`. It reads `?` as one code unit, `*` as any run, and `~` before
//   `?` or `*` as that character; any other `~` is itself, as in MATCH
//   (`fixtures/calculated.json`: `MatchTildePlain`, `MatchTildeEnd`). The
//   matcher has no backtracking: it finds the first segment of the pattern at the leftmost
//   position, then each later segment at the leftmost position after the one before. A later
//   start cannot match when the leftmost one fails, so the work is linear in the positions times
//   the pattern, and each compared code unit is one step.
// - REPLACE and REPLACEB append `string-2` when `start-pos` is past the end (18.17.7.272,
//   18.17.7.273, and their examples), and give #VALUE! below 1, as MID does for a start of 0
//   (`fixtures/calculated.json`: `Functions!C27`).
// - REPT, REPLACE, REPLACEB and SUBSTITUTE refuse a result above `MAX_TEXT` code units
//   (`args.ts`). REPT checks the length before it writes any of it, so a count such as 1E+300
//   allocates nothing (18.17.7.274).
// - SUBSTITUTE compares code units with case and replaces matches from the left without overlap.
//   An occurrence of 0 or less is #VALUE! (18.17.7.304). Three calls have no stated value, and
//   are `function-not-calculated`: an occurrence above 0 and below 1; an empty `old-string`; and
//   an occurrence past the last of one or more matches. For the last one, 18.17.7.304 replaces
//   one occurrence that does not exist, but its example
//   `SUBSTITUTE("abcaaabca","a","",10)` = "bcbc" replaces each of the five.
import { asciiUpper, errorValue, numberResult } from '../../../formula/formula-values';
import type { RunCounter } from '../../engine-limits';
import type { StackValue } from '../../evaluate';
import { eager, ONE, type FunctionEntry } from '../../functions/table';
import {
  countOf,
  isAscii,
  MAX_TEXT,
  notCalculated,
  numberOf,
  ones,
  stopOf,
  textLocale,
  textOf,
  written,
  writtenBy,
} from './args';

/** Each code unit of `text` is read once; a byte call also needs ASCII text. */
function readText(text: string, bytes: boolean, counter: RunCounter): boolean {
  counter.step(text.length);
  return !bytes || isAscii(text);
}

const LENB = eager(1, 1, ONE, (args, context) => {
  const text = textOf(ones(args)[0]!, context.counter);
  if (typeof text !== 'string') return text;
  return readText(text, true, context.counter) ? numberResult(text.length) : textLocale();
});

/** LEFTB or RIGHTB: the text, then the count, 1 when it is not given and 0 when it is empty. */
function sideBytes(fromEnd: boolean): FunctionEntry {
  return {
    ...eager(1, 2, ONE, (args, context) => {
      const values = ones(args);
      const stop = stopOf(values);
      if (stop) return stop;
      const text = textOf(values[0]!, context.counter);
      if (typeof text !== 'string') return text;
      const count = values.length > 1 ? countOf(values[1]!, 0, context.counter) : 1;
      if (typeof count !== 'number') return count;
      if (!readText(text, true, context.counter)) return textLocale();
      const k = Math.min(count, text.length);
      return written([fromEnd ? text.slice(text.length - k) : text.slice(0, k)], context.counter);
    }),
    empty: 1,
  };
}

const MIDB = eager(3, 3, ONE, (args, context) => {
  const values = ones(args);
  const stop = stopOf(values);
  if (stop) return stop;
  const text = textOf(values[0]!, context.counter);
  if (typeof text !== 'string') return text;
  const start = countOf(values[1]!, 1, context.counter);
  if (typeof start !== 'number') return start;
  const count = countOf(values[2]!, 0, context.counter);
  if (typeof count !== 'number') return count;
  if (!readText(text, true, context.counter)) return textLocale();
  const from = Math.min(start - 1, text.length);
  return written([text.slice(from, from + Math.min(count, text.length - from))], context.counter);
});

/** One unit of a SEARCH pattern: a code unit, or `?` for any one code unit. */
type Unit = number | 'any';

/**
 * The segments of a SEARCH pattern between its `*` wildcards, and whether the pattern starts
 * with `*`. A `~` before `?` or `*` gives that character; every other `~` is itself.
 */
function patternOf(pattern: string): { segments: Unit[][]; leadingStar: boolean } {
  const segments: Unit[][] = [[]];
  for (let i = 0; i < pattern.length; i += 1) {
    const c = pattern.charCodeAt(i);
    if (c === 0x7e && i + 1 < pattern.length) {
      const next = pattern.charCodeAt(i + 1);
      if (next === 0x3f || next === 0x2a) {
        segments.at(-1)!.push(next);
        i += 1;
        continue;
      }
    }
    if (c === 0x2a) segments.push([]);
    else segments.at(-1)!.push(c === 0x3f ? 'any' : c);
  }
  return { segments, leadingStar: segments[0]!.length === 0 && segments.length > 1 };
}

/** Whether `segment` matches `text` at `at`; each compared code unit is one step. */
function matchesAt(segment: readonly Unit[], text: string, at: number, counter: RunCounter) {
  for (let j = 0; j < segment.length; j += 1) {
    counter.step(1);
    const unit = segment[j]!;
    if (unit !== 'any' && text.charCodeAt(at + j) !== unit) return false;
  }
  return true;
}

/** The leftmost position at or after `from` where `segment` matches, or -1. */
function leftmost(segment: readonly Unit[], text: string, from: number, counter: RunCounter) {
  for (let i = from; i + segment.length <= text.length; i += 1)
    if (matchesAt(segment, text, i, counter)) return i;
  return -1;
}

/**
 * The 0-based position of the first match of the pattern at or after `from`, or -1. Without
 * wildcards the pattern is one literal segment.
 */
function find(pattern: Unit[][], leadingStar: boolean, text: string, from: number, c: RunCounter) {
  let start = from;
  let at = from;
  for (let s = 0; s < pattern.length; s += 1) {
    const segment = pattern[s]!;
    if (segment.length === 0) continue;
    const found = leftmost(segment, text, at, c);
    if (found < 0) return -1;
    if (s === 0 && !leadingStar) start = found;
    at = found + segment.length;
  }
  return start;
}

/** FIND, FINDB, SEARCH or SEARCHB. */
function search(wildcards: boolean, bytes: boolean): FunctionEntry {
  return {
    ...eager(2, 3, ONE, (args, context) => {
      const counter = context.counter;
      const values = ones(args);
      const stop = stopOf(values);
      if (stop) return stop;
      const needle = textOf(values[0]!, counter);
      if (typeof needle !== 'string') return needle;
      const haystack = textOf(values[1]!, counter);
      if (typeof haystack !== 'string') return haystack;
      const start = values.length > 2 ? countOf(values[2]!, 1, counter) : 1;
      if (typeof start !== 'number') return start;
      const asciiNeeded = bytes || wildcards;
      if (!readText(needle, asciiNeeded, counter)) return textLocale();
      if (!readText(haystack, asciiNeeded, counter)) return textLocale();
      // An empty text is found in any text, and position 1 is the assumed start in each text.
      const last = needle.length === 0 ? Math.max(haystack.length, 1) : haystack.length;
      if (start > last) return errorValue('#VALUE!');
      if (needle.length === 0) return numberResult(start);
      let pattern: Unit[][];
      let leadingStar = false;
      let text = haystack;
      if (wildcards) {
        // Without case: both texts in ASCII upper case, one written code unit each.
        counter.step(needle.length + haystack.length);
        const read = patternOf(asciiUpper(needle));
        pattern = read.segments;
        leadingStar = read.leadingStar;
        text = asciiUpper(haystack);
      } else {
        pattern = [[]];
        for (let i = 0; i < needle.length; i += 1) pattern[0]!.push(needle.charCodeAt(i));
      }
      const at = find(pattern, leadingStar, text, start - 1, counter);
      return at < 0 ? errorValue('#VALUE!') : numberResult(at + 1);
    }),
    empty: 2,
  };
}

/** REPLACE or REPLACEB: `string-1`, `start-pos`, a count, `string-2`. */
function replace(bytes: boolean): FunctionEntry {
  const name = bytes ? 'REPLACEB' : 'REPLACE';
  return eager(4, 4, ONE, (args, context) => {
    const counter = context.counter;
    const values = ones(args);
    const stop = stopOf(values);
    if (stop) return stop;
    const text = textOf(values[0]!, counter);
    if (typeof text !== 'string') return text;
    const start = countOf(values[1]!, 1, counter);
    if (typeof start !== 'number') return start;
    const count = countOf(values[2]!, 0, counter);
    if (typeof count !== 'number') return count;
    const insert = textOf(values[3]!, counter);
    if (typeof insert !== 'string') return insert;
    if (bytes && !readText(text, true, counter)) return textLocale();
    const from = Math.min(start - 1, text.length);
    const end = from + Math.min(count, text.length - from);
    return writtenBy(name, [text.slice(0, from), insert, text.slice(end)], counter);
  });
}

const REPT = eager(2, 2, ONE, (args, context) => {
  const counter = context.counter;
  const values = ones(args);
  const stop = stopOf(values);
  if (stop) return stop;
  const text = textOf(values[0]!, counter);
  if (typeof text !== 'string') return text;
  const count = countOf(values[1]!, 0, counter);
  if (typeof count !== 'number') return count;
  if (text.length === 0 || count === 0) return written([''], counter);
  if (text.length * count > MAX_TEXT) return notCalculated('REPT');
  // The whole result before any of it: a count past the budget throws here, with nothing built.
  counter.step(text.length * count);
  let out = '';
  let block = text;
  for (let left = count; left > 0; left = Math.floor(left / 2)) {
    if (left % 2 === 1) out += block;
    if (left > 1) block += block;
  }
  return { kind: 'string', text: out } satisfies StackValue;
});

const SUBSTITUTE = {
  ...eager(3, 4, ONE, (args, context) => {
    const counter = context.counter;
    const values = ones(args);
    const stop = stopOf(values);
    if (stop) return stop;
    const text = textOf(values[0]!, counter);
    if (typeof text !== 'string') return text;
    const old = textOf(values[1]!, counter);
    if (typeof old !== 'string') return old;
    const insert = textOf(values[2]!, counter);
    if (typeof insert !== 'string') return insert;
    let only = 0;
    if (values.length > 3) {
      const n = numberOf(values[3]!, counter);
      if (typeof n !== 'number') return n;
      if (n <= 0) return errorValue('#VALUE!');
      only = Math.trunc(n);
      if (only < 1) return notCalculated('SUBSTITUTE');
    }
    counter.step(text.length);
    if (old.length === 0) return notCalculated('SUBSTITUTE');
    counter.step(old.length);
    const segment = Array.from({ length: old.length }, (_, i) => old.charCodeAt(i));
    const parts: string[] = [];
    let kept = 0;
    let seen = 0;
    for (let at = leftmost(segment, text, 0, counter); at >= 0;) {
      seen += 1;
      if (only === 0 || seen === only) {
        parts.push(text.slice(kept, at), insert);
        kept = at + old.length;
        if (only !== 0) break;
      }
      at = leftmost(segment, text, at + old.length, counter);
    }
    if (seen > 0 && only > seen) return notCalculated('SUBSTITUTE');
    parts.push(kept === 0 ? text : text.slice(kept));
    return writtenBy('SUBSTITUTE', parts, counter);
  }),
  empty: 3,
} satisfies FunctionEntry;

/** The string entries, by folded name. */
export const STRING_ENTRIES: readonly (readonly [string, FunctionEntry])[] = [
  ['FIND', search(false, false)],
  ['FINDB', search(false, true)],
  ['LEFTB', sideBytes(false)],
  ['LENB', LENB],
  ['MIDB', MIDB],
  ['REPLACE', replace(false)],
  ['REPLACEB', replace(true)],
  ['REPT', REPT],
  ['RIGHTB', sideBytes(true)],
  ['SEARCH', search(true, false)],
  ['SEARCHB', search(true, true)],
  ['SUBSTITUTE', SUBSTITUTE],
];
