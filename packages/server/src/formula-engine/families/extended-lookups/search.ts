/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// XMATCH and XLOOKUP are extension functions. The connected writer tests cover each search
// mode, including omitted arguments and the sort order required for binary search.
//
// The search reuses the rules of the first set and of the criteria family where they apply:
//
// - A line is one row or one column of one reference area, or of an array (design D4). A
//   reference reads its existing cells only, one step each (`context.values`). An array reads
//   each item, one step each. Every other shape is refused.
// - `exact`: equality of design D3 (`compareValues`): numbers as doubles, logical values as
//   themselves, and ASCII text without case. Text outside ASCII gives `text-locale`. A key of
//   another type, an empty key and an error key do not match, as for the exact MATCH.
// - `smaller` and `larger`: an equal key, else the nearest key below or above the lookup value.
//   The keys need no order: the search reads each key once. The lookup value and every non-empty
//   key must be numbers, or texts of ASCII letters, digits and U+0020 (design D3, `text-locale`
//   for other text). A key of another type is refused, so no mixed order is guessed.
// - `pattern`: the wildcards `?` and `*`, with `~` before a literal `?`, `*` or `~`, through the
//   criteria pattern matcher. Other text stays literal, including comparison signs and digits.
// - Binary modes require keys in the indicated order. They read only the probed positions.
// - `forward` takes the first match in line order and stops reading. `reverse` reads the whole
//   line and takes the last match. Of equal nearest keys, `forward` takes the first and `reverse`
//   the last.
// - Each text code unit that a comparison reads counts one step before the comparison.
import {
  compareValues,
  isAsciiText,
  unsupported,
  type CalculatedValue,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../../formula/formula-values';
import { compilePattern, matchesPattern } from '../../criteria/criteria';
import type { RunCounter } from '../../engine-limits';
import type { ArrayValue, Reference, StackValue } from '../../evaluate';
import type { FunctionContext } from '../../functions/table';

/** A search form with no decided result here. The caller refuses with its name. */
export const REFUSED = 'refused';
export type Refused = typeof REFUSED;

export type MatchMode = 'exact' | 'smaller' | 'larger' | 'pattern';
export type SearchMode = 'forward' | 'reverse' | 'ascending' | 'descending';

/** The numeric mode codes of the saved extension calls. */
export const MATCH_CODES: ReadonlyMap<number, MatchMode> = new Map([
  [0, 'exact'],
  [-1, 'smaller'],
  [1, 'larger'],
  [2, 'pattern'],
]);
export const SEARCH_CODES: ReadonlyMap<number, SearchMode> = new Map([
  [1, 'forward'],
  [-1, 'reverse'],
  [2, 'ascending'],
  [-2, 'descending'],
]);

/** A table of one area: a reference of one area or an array, with its size. */
export type Table =
  | {
      readonly kind: 'reference';
      readonly ref: Reference;
      readonly rows: number;
      readonly cols: number;
    }
  | {
      readonly kind: 'array';
      readonly array: ArrayValue;
      readonly rows: number;
      readonly cols: number;
    };

/** The table of a value, or undefined for several areas, an empty value or an unsupported one. */
export function tableOf(value: StackValue): Table | undefined {
  if (value.kind === 'reference') {
    if (value.areas.length !== 1) return undefined;
    const a = value.areas[0]!;
    return {
      kind: 'reference',
      ref: value,
      rows: a.bottom - a.top + 1,
      cols: a.right - a.left + 1,
    };
  }
  if (value.kind === 'array')
    return { kind: 'array', array: value, rows: value.rows, cols: value.cols };
  if (value.kind === 'empty' || value.kind === 'unsupported') return undefined;
  // One value is a 1x1 array (18.17.2.4).
  const item = value as CalculatedValue;
  return {
    kind: 'array',
    array: { kind: 'array', rows: 1, cols: 1, items: [item] },
    rows: 1,
    cols: 1,
  };
}

/** A line: a table of one row or one column. `across` is a row of more than one cell. */
export interface Line {
  readonly table: Table;
  readonly across: boolean;
  readonly length: number;
}

/** The line of a value, or undefined for a shape of several rows and several columns. */
export function lineOf(value: StackValue): Line | undefined {
  const table = tableOf(value);
  if (!table || (table.rows > 1 && table.cols > 1)) return undefined;
  const across = table.rows === 1 && table.cols > 1;
  return { table, across, length: across ? table.cols : table.rows };
}

/** Visit the values of a line in order with their offsets: `false` stops the read. */
function readLine(
  line: Line,
  context: FunctionContext,
  visit: (value: OperandValue, at: number) => boolean
): Unsupported | undefined {
  const { table, across } = line;
  if (table.kind === 'reference') {
    const a = table.ref.areas[0]!;
    return context.values(table.ref, (value, row, col) =>
      visit(value, across ? col - a.left : row - a.top)
    );
  }
  for (let i = 0; i < line.length; i += 1) {
    context.counter.step();
    if (!visit(table.array.items[i]!, i)) return undefined;
  }
  return undefined;
}

/**
 * A mode argument: a number whose value is a code of `codes`. Any other value, also a text, a
 * logical value or a fraction, is refused. An error or an unsupported value stops the call.
 */
export function modeArg<T>(
  value: OperandValue | Unsupported,
  codes: ReadonlyMap<number, T>
): T | Stop | Refused {
  if (value.kind === 'unsupported' || value.kind === 'error') return value;
  if (value.kind !== 'number') return REFUSED;
  return codes.get(value.value) ?? REFUSED;
}

/** Whether text holds ASCII letters, ASCII digits and U+0020 only (design D3). */
function isOrderedText(text: string): boolean {
  for (let i = 0; i < text.length; i += 1) {
    const c = text.charCodeAt(i);
    const letter = (c >= 65 && c <= 90) || (c >= 97 && c <= 122);
    if (!letter && !(c >= 48 && c <= 57) && c !== 32) return false;
  }
  return true;
}

/** -1, 0 or 1 by the order of design D3, or the value that stops. */
function order(a: OperandValue, b: OperandValue): number | Stop {
  const equal = compareValues('=', a, b);
  if (equal.kind !== 'boolean') return equal as Stop;
  if (equal.value) return 0;
  const less = compareValues('<', a, b);
  if (less.kind !== 'boolean') return less as Stop;
  return less.value ? -1 : 1;
}

/** Count the code units of a text before a comparison reads them. */
function countText(value: OperandValue, counter: RunCounter): void {
  if (value.kind === 'string') counter.step(value.text.length);
}

/**
 * The offset of the matching key along `line`, -1 for none, the value that stops, or `refused`
 * for a form with no decided result.
 */
export function search(
  lookup: OperandValue,
  line: Line,
  match: MatchMode,
  direction: SearchMode,
  context: FunctionContext
): number | Stop | Refused {
  if (direction === 'ascending' || direction === 'descending') {
    return binarySearch(lookup, line, match, direction === 'descending', context);
  }
  if (match === 'pattern') return patternSearch(lookup, line, direction, context);
  if (match === 'exact') return exactSearch(lookup, line, direction, context);
  return nearestSearch(lookup, line, match === 'smaller', direction, context);
}

/** Read one key without expanding the interval between probes. */
function keyAt(
  line: Line,
  at: number,
  context: FunctionContext
): OperandValue | Unsupported | Refused {
  const { table, across } = line;
  if (table.kind === 'array') {
    context.counter.step();
    return table.array.items[at]!;
  }
  if (!context.references) return REFUSED;
  const area = table.ref.areas[0]!;
  const row = area.top + (across ? 0 : at);
  const col = area.left + (across ? at : 0);
  return context.references.scalar({
    ...table.ref,
    areas: [{ ...area, top: row, left: col, bottom: row, right: col }],
  });
}

/**
 * The caller specifies the sort order. A binary search cannot verify the whole line.
 * Reject incompatible keys and order reversals among the keys that it probes.
 * A miss leaves the two nearest keys on opposite sides of the insertion point.
 */
function binarySearch(
  lookup: OperandValue,
  line: Line,
  match: MatchMode,
  descending: boolean,
  context: FunctionContext
): number | Stop | Refused {
  if (match === 'pattern' || (lookup.kind !== 'number' && lookup.kind !== 'string')) return REFUSED;
  const { counter } = context;
  countText(lookup, counter);
  if (lookup.kind === 'string' && !isOrderedText(lookup.text)) return unsupported('text-locale');
  let low = 0;
  let high = line.length - 1;
  let smaller: OperandValue | undefined;
  let larger: OperandValue | undefined;
  while (low <= high) {
    const at = low + Math.floor((high - low) / 2);
    const key = keyAt(line, at, context);
    if (key === REFUSED || key.kind === 'unsupported') return key;
    if (key.kind !== lookup.kind) return REFUSED;
    countText(key, counter);
    if (key.kind === 'string' && !isOrderedText(key.text)) return unsupported('text-locale');
    if (smaller) {
      countText(smaller, counter);
      countText(key, counter);
      const side = order(key, smaller);
      if (typeof side !== 'number') return side;
      if (side < 0) return REFUSED;
    }
    if (larger) {
      countText(larger, counter);
      countText(key, counter);
      const side = order(key, larger);
      if (typeof side !== 'number') return side;
      if (side > 0) return REFUSED;
    }
    countText(lookup, counter);
    const side = order(key, lookup);
    if (typeof side !== 'number') return side;
    if (side === 0) return at;
    if (side < 0) smaller = key;
    else larger = key;
    if (descending ? side > 0 : side < 0) low = at + 1;
    else high = at - 1;
  }
  if (match === 'exact') return -1;
  const at = (match === 'smaller') === descending ? low : high;
  return at < 0 || at >= line.length ? -1 : at;
}

function exactSearch(
  lookup: OperandValue,
  line: Line,
  direction: SearchMode,
  context: FunctionContext
): number | Stop | Refused {
  const counter = context.counter;
  // An empty lookup value has no decided reading here.
  if (lookup.kind === 'empty' || lookup.kind === 'error') return REFUSED;
  countText(lookup, counter);
  if (lookup.kind === 'string' && !isAsciiText(lookup.text)) return unsupported('text-locale');
  let found = -1;
  let stop: Stop | undefined;
  const input = readLine(line, context, (value, at) => {
    if (value.kind !== lookup.kind) return true;
    countText(value, counter);
    const equal = compareValues('=', value, lookup);
    if (equal.kind !== 'boolean') {
      stop = equal as Stop;
      return false;
    }
    if (!equal.value) return true;
    found = at;
    return direction === 'reverse';
  });
  return input ?? stop ?? found;
}

function nearestSearch(
  lookup: OperandValue,
  line: Line,
  below: boolean,
  direction: SearchMode,
  context: FunctionContext
): number | Stop | Refused {
  const counter = context.counter;
  if (lookup.kind !== 'number' && lookup.kind !== 'string') return REFUSED;
  countText(lookup, counter);
  if (lookup.kind === 'string' && !isOrderedText(lookup.text)) return unsupported('text-locale');
  let exact = -1;
  let best: { at: number; value: OperandValue } | undefined;
  let stop: Stop | Refused | undefined;
  const input = readLine(line, context, (value, at) => {
    if (value.kind === 'empty') return true;
    if (value.kind !== lookup.kind) {
      stop = REFUSED;
      return false;
    }
    countText(value, counter);
    if (value.kind === 'string' && !isOrderedText(value.text)) {
      stop = unsupported('text-locale');
      return false;
    }
    const side = order(value, lookup);
    if (typeof side !== 'number') {
      stop = side;
      return false;
    }
    if (side === 0) {
      exact = at;
      return direction === 'reverse';
    }
    if (below ? side > 0 : side < 0) return true;
    if (best !== undefined) {
      countText(value, counter);
      const closer = order(value, best.value);
      if (typeof closer !== 'number') {
        stop = closer;
        return false;
      }
      // Nearer to the lookup value, or equal and later in a reverse search.
      const nearer = below ? closer > 0 : closer < 0;
      if (!nearer && !(closer === 0 && direction === 'reverse')) return true;
    }
    best = { at, value };
    return true;
  });
  if (input) return input;
  if (stop !== undefined) return stop;
  return exact >= 0 ? exact : (best?.at ?? -1);
}

function patternSearch(
  lookup: OperandValue,
  line: Line,
  direction: SearchMode,
  context: FunctionContext
): number | Stop | Refused {
  const counter = context.counter;
  if (lookup.kind !== 'string') return REFUSED;
  countText(lookup, counter);
  if (!isAsciiText(lookup.text)) return unsupported('text-locale');
  // Treat lookup text literally, including digits and comparison signs. Only wildcard
  // characters and their escapes have special meaning here.
  const pattern = compilePattern(lookup.text);
  if (pattern === 'tilde') return REFUSED;
  if (pattern === null) return exactSearch(lookup, line, direction, context);
  let found = -1;
  let stop: Stop | undefined;
  const input = readLine(line, context, (value, at) => {
    if (value.kind !== 'string') return true;
    countText(value, counter);
    if (!isAsciiText(value.text)) {
      stop = unsupported('text-locale');
      return false;
    }
    if (!matchesPattern(pattern.units, value.text, counter)) return true;
    found = at;
    return direction === 'reverse';
  });
  return input ?? stop ?? found;
}
