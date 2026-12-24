/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The lookup group of the formula engine (design D5, task 6.4): VLOOKUP (ECMA-376 Part 1,
// 18.17.7.343), INDEX (18.17.7.166), and MATCH (18.17.7.204).
//
// - Keys are the existing cells of the key column or row, read in order, one step each (design
//   D4). An array constant is read item by item, one step each.
// - An exact match compares numbers as doubles, logical values as themselves
//   (`VlookupLogicalKeys`), and ASCII text without case. Text outside ASCII in the lookup value,
//   or in a text key that it compares, gives `text-locale`. An empty key cell is skipped, with or
//   without an `x:c` (the measured record, `VlookupEmptyKey`). An empty lookup value is the text
//   "" (`MatchEmptyFour`, `MatchEmptyThree`). A text lookup value with `*`, `?`, or `~` is a
//   pattern (18.17.7.204, 18.17.7.343): `~` makes the next character literal, and a `~` at the end
//   is literal (`MatchTildePlain`, `MatchTildeEnd`). The matcher has no backtracking regular
//   expression (`matchesPattern` states its bound).
// - Text work: each pass over a text, or over the units of a pattern, counts one step for each
//   code unit before it reads them, and a comparison counts the code units that it can read.
// - An approximate match (VLOOKUP with TRUE or no flag, MATCH 1 or no type, MATCH -1) needs
//   existing keys of one type, all numbers or all texts, of the type of the lookup value,
//   strictly sorted (descending for MATCH -1, `MatchDescending`), with no empty cell between
//   them. Other keys give `unsorted-lookup`. Texts compare by their ASCII upper case
//   (`VlookupCase`), and a text key or lookup value outside ASCII letters, ASCII digits, and
//   U+0020 gives `text-locale`. The check reads every key. An empty lookup value is #N/A with
//   number keys (`VlookupEmptyApprox`) and the text "" with text keys (`VlookupEmptyTextRow`).
// - A position, a column number, or a match type takes its integer part (`IndexFraction`,
//   `VlookupColumnFraction`, `MatchTypeHalf`). A negative position is #VALUE!
//   (`IndexNegative`). Out of bounds is #REF!; a col-index-num below 1 is #VALUE!
//   (18.17.7.343); a match type outside -1, 0, and 1, and a 2-D lookup-array, are #VALUE!
//   (`MatchTypeTwo`, `MatchTwoDimensions`). An empty VLOOKUP flag is FALSE
//   (`VlookupEmptyFlag`), and an empty MATCH type is 0 (`MatchEmptyType`), where 18.17.7.204 gives
//   1 only for an omitted one.
// - INDEX gives a reference to the part of a reference that it finds, or the part of an array:
//   one cell, or a whole row or column for a 0 or an empty number, which the formula reads by
//   its parameter kind (18.17.7.166, `IndexZero2`, `IndexRowOnlyB9`, `IndexArrayRow`). VLOOKUP
//   gives the value of the one cell that it finds (18.17.7.343: "any", the value), read as an
//   input, so a sheet table and an array give the same value to the function around it: an
//   argument of a function, not a value in a reference. A cell that is empty gives the number 0
//   (design D3, the measured record, `VlookupEmptyRef` and the aggregates around it).
// - INDEX of a reference of several areas takes area 1 when the area-number is absent, and a
//   reference alone gives that area (18.17.7.166). VLOOKUP and MATCH over several areas, INDEX of
//   an array alone, and an area number with an array, are forms that no measurement decides:
//   `function-not-calculated` with the name.
// - Arguments stop the call as an operator's operands do (design D3): an unsupported argument
//   first, then the leftmost error. Each call reads every argument first.
import {
  booleanValue,
  EMPTY,
  errorValue,
  isAsciiText,
  numberResult,
  toLogical,
  unsupported,
  type CalculatedValue,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../formula/formula-values';
import { lowerBound } from '../criteria/shared-ranges';
import type { RunCounter } from '../engine-limits';
import type { ArrayValue, Reference, StackValue } from '../evaluate';
import {
  eager,
  numberArg,
  type ArgumentKind,
  type FunctionArg,
  type FunctionContext,
  type FunctionEntry,
} from './table';

/** A one-value argument as a function receives it. */
const one = (arg: FunctionArg | undefined) => arg as OperandValue | Unsupported;

/** The value of a form that the engine does not calculate. */
const notCalculated = (name: string) => unsupported('function-not-calculated', name);

/** The first unsupported value, then the leftmost error, or undefined (design D3). */
function stopOf(values: readonly (StackValue | null | undefined)[]): Stop | undefined {
  for (const v of values) if (v && v.kind === 'unsupported') return v;
  for (const v of values) if (v && v.kind === 'error') return v;
  return undefined;
}

/**
 * A table of one area: a reference of one area, an array, or one value as a 1x1 array. A
 * reference of several areas is undefined.
 */
type Table =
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

function tableOf(value: StackValue): Table | undefined {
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
  const item = value as CalculatedValue;
  return {
    kind: 'array',
    array: { kind: 'array', rows: 1, cols: 1, items: [item] },
    rows: 1,
    cols: 1,
  };
}

/** The cell at 0-based `row` and `col` of a table: a reference to it, or the array item. */
function cellOf(table: Table, row: number, col: number): StackValue {
  if (table.kind === 'array') return table.array.items[row * table.cols + col]!;
  const a = table.ref.areas[0]!;
  const r = a.top + row;
  const c = a.left + col;
  const area = { top: r, left: c, bottom: r, right: c, ...(a.prefix ? { prefix: a.prefix } : {}) };
  return { kind: 'reference', sheet: table.ref.sheet, areas: [area] };
}

/**
 * The value of the cell at 0-based `row` and `col` of a table, as VLOOKUP returns it
 * (18.17.7.343): an array item, or the value of the sheet cell, read as an input through
 * `context.values`, which counts its steps. An empty cell, with or without an `x:c`, is the
 * number 0 (design D3, `VlookupEmptyRef`).
 */
function valueAt(
  table: Table,
  row: number,
  col: number,
  context: FunctionContext
): OperandValue | Unsupported {
  const cell = cellOf(table, row, col);
  let value: OperandValue = EMPTY;
  if (cell.kind !== 'reference') value = cell as OperandValue;
  else {
    const input = context.values(cell, (v) => {
      value = v;
      return false;
    });
    if (input) return input;
  }
  return value.kind === 'empty' ? ZERO : value;
}

const ZERO: OperandValue = { kind: 'number', value: 0 };

/** A visit of one key, with its offset along the line: `false` stops the read. */
type KeyVisit = (value: OperandValue, index: number) => boolean;

/**
 * Read the keys of a table in order: column 0 of the rows, or row 0 of the columns when
 * `across`. A reference reads its existing cells through `context.values`, one step each. An
 * array reads each key item where it is, one step each before the read, with no copy.
 */
function readKeys(
  table: Table,
  across: boolean,
  context: FunctionContext,
  visit: KeyVisit
): Unsupported | undefined {
  if (table.kind === 'reference') {
    const a = table.ref.areas[0]!;
    const area = across ? { ...a, bottom: a.top } : { ...a, right: a.left };
    const line: StackValue = { kind: 'reference', sheet: table.ref.sheet, areas: [area] };
    return context.values(line, (value, row, col) =>
      visit(value, across ? col - a.left : row - a.top)
    );
  }
  const count = across ? table.cols : table.rows;
  for (let i = 0; i < count; i += 1) {
    context.counter.step();
    if (!visit(table.array.items[across ? i : i * table.cols]!, i)) return undefined;
  }
  return undefined;
}

/**
 * A position argument: its integer part, or a stop. A negative integer part is #VALUE!, so -0.5
 * is 0 (the measured record, `IndexNegative`, `IndexNegativeFraction`).
 */
function positionArg(value: OperandValue | Unsupported, counter: RunCounter): number | Stop {
  const n = numberArg(value, counter);
  if (typeof n !== 'number') return n;
  const t = Math.trunc(n);
  return t < 0 ? errorValue('#VALUE!') : t;
}

/**
 * The part of a table at 1-based `row` and `col`, where 0 is every row or every column: one
 * cell, a whole row, a whole column, or the whole table (18.17.7.166). A reference gives a
 * reference to the part; an array gives the item, or a new array whose items count one step
 * each before the copy.
 */
function partOf(table: Table, row: number, col: number, counter: RunCounter): StackValue {
  const r0 = row === 0 ? 0 : row - 1;
  const r1 = row === 0 ? table.rows - 1 : row - 1;
  const c0 = col === 0 ? 0 : col - 1;
  const c1 = col === 0 ? table.cols - 1 : col - 1;
  if (r0 === r1 && c0 === c1) return cellOf(table, r0, c0);
  if (table.kind === 'reference') {
    const a = table.ref.areas[0]!;
    const area = {
      top: a.top + r0,
      left: a.left + c0,
      bottom: a.top + r1,
      right: a.left + c1,
      ...(a.prefix ? { prefix: a.prefix } : {}),
    };
    return { kind: 'reference', sheet: table.ref.sheet, areas: [area] };
  }
  const rows = r1 - r0 + 1;
  const cols = c1 - c0 + 1;
  counter.step(rows * cols);
  const items: CalculatedValue[] = [];
  for (let r = r0; r <= r1; r += 1)
    for (let c = c0; c <= c1; c += 1) items.push(table.array.items[r * table.cols + c]!);
  return { kind: 'array', rows, cols, items };
}

const upperUnit = (c: number) => (c >= 97 && c <= 122 ? c - 32 : c);

/** A lookup text: with a code unit outside ASCII, plain ASCII, or ASCII with `*`, `?`, or `~`. */
function keyForm(text: string): 'locale' | 'plain' | 'pattern' {
  let pattern = false;
  for (let i = 0; i < text.length; i += 1) {
    const c = text.charCodeAt(i);
    if (c > 127) return 'locale';
    if (c === 42 || c === 63 || c === 126) pattern = true;
  }
  return pattern ? 'pattern' : 'plain';
}

/**
 * A part of a pattern between two `*`: literal code units (upper case) and `?`. A literal segment
 * has a failure table for a KMP search. A segment with `?` has a bit mask for each code unit that
 * it holds, and one for `?`, each `bits` words long, for a shift-and search.
 */
interface Segment {
  readonly units: readonly (number | '?')[];
  readonly fail?: Int32Array;
  readonly bits?: number;
  readonly masks?: ReadonlyMap<number, Uint32Array>;
  readonly any?: Uint32Array;
}

/** A pattern split at `*`: its segments, and whether it holds, starts, or ends with a `*`. */
interface Pattern {
  readonly segments: readonly Segment[];
  readonly star: boolean;
  readonly leading: boolean;
  readonly trailing: boolean;
}

/**
 * Compile the ASCII lookup text of a pattern once for a lookup: one pass over the text, one step
 * for each code unit before it. A `~` makes the next character literal, whatever it is, and a
 * `~` at the end is a literal `~`: the measured record holds both (`MatchTildePlain`,
 * `MatchTildeEnd`).
 */
function compilePattern(text: string, counter: RunCounter): Pattern {
  counter.step(text.length);
  const segments: Segment[] = [];
  let current: (number | '?')[] = [];
  let wild = false;
  let star = false;
  let trailing = false;
  const close = () => {
    if (current.length > 0) segments.push(segmentOf(current, wild, counter));
    current = [];
    wild = false;
  };
  for (let i = 0; i < text.length; i += 1) {
    const c = text.charCodeAt(i);
    trailing = c === 42;
    if (c === 126 && i + 1 < text.length) {
      i += 1;
      current.push(upperUnit(text.charCodeAt(i)));
    } else if (c === 42) {
      star = true;
      close();
    } else if (c === 63) {
      wild = true;
      current.push('?');
    } else current.push(upperUnit(c));
  }
  close();
  return { segments, star, leading: text.charCodeAt(0) === 42, trailing };
}

/**
 * The tables of one segment: one pass over its units, one step for each unit before it. A KMP
 * table counts one step more for each fall back, at most one for each unit. A shift-and mask
 * counts `bits` steps before it is made. The units are ASCII, so there are at most 128 masks:
 * the tables of a segment are linear in its length.
 */
function segmentOf(units: (number | '?')[], wild: boolean, counter: RunCounter): Segment {
  counter.step(units.length);
  if (!wild) {
    // The KMP failure table: the length of the longest proper border of each prefix.
    const fail = new Int32Array(units.length);
    for (let i = 1, k = 0; i < units.length; i += 1) {
      while (k > 0 && units[i] !== units[k]) {
        counter.step();
        k = fail[k - 1]!;
      }
      if (units[i] === units[k]) k += 1;
      fail[i] = k;
    }
    return { units, fail };
  }
  const bits = Math.ceil(units.length / 32);
  counter.step(bits);
  const any = new Uint32Array(bits);
  const masks = new Map<number, Uint32Array>();
  for (let i = 0; i < units.length; i += 1) {
    const u = units[i]!;
    if (u === '?') {
      any[i >> 5]! |= 1 << (i & 31);
      continue;
    }
    let mask = masks.get(u);
    if (!mask) {
      counter.step(bits);
      mask = new Uint32Array(bits);
      masks.set(u, mask);
    }
    mask[i >> 5]! |= 1 << (i & 31);
  }
  return { units, bits, masks, any };
}

/** Whether `segment` matches `text` at `at`, one step for each unit compared. */
function matchesAt(segment: Segment, text: string, at: number, counter: RunCounter): boolean {
  for (let i = 0; i < segment.units.length; i += 1) {
    counter.step();
    const u = segment.units[i]!;
    if (u !== '?' && u !== upperUnit(text.charCodeAt(at + i))) return false;
  }
  return true;
}

/**
 * The first start of `segment` in `text` from `from`, with its end at or before `to`, or -1. A
 * segment longer than the part of the text reads none of it. A literal segment uses a KMP
 * search: one step for each code unit read and each fall back, at most two for each code unit,
 * so linear in the text. A segment of L units with `?` uses a shift-and search: ceil(L / 32)
 * steps for each code unit read, one for each word of its state. Any answer needs at least L
 * code units. Reserve that minimum before allocating the state. At the fixed D6 limit of
 * 10,000,000 steps a search thus processes at most 559 words per unit (17,889 * 560 exceeds
 * the limit). For a variable limit, the cost is O(text length * ceil(L / 32)). Neither search
 * goes back in the text.
 */
function findSegment(
  segment: Segment,
  text: string,
  from: number,
  to: number,
  counter: RunCounter
): number {
  const units = segment.units;
  const n = units.length;
  if (to - from < n) return -1;
  if (segment.fail) {
    const fail = segment.fail;
    let k = 0;
    for (let i = from; i < to; i += 1) {
      counter.step();
      const c = upperUnit(text.charCodeAt(i));
      while (k > 0 && units[k] !== c) {
        counter.step();
        k = fail[k - 1]!;
      }
      if (units[k] === c) k += 1;
      if (k === n) return i - n + 1;
    }
    return -1;
  }
  const bits = segment.bits!;
  counter.step(n * bits);
  // The first row starts with an empty state. All words except the first stay at zero.
  const state = new Uint32Array(bits);
  state[0] = Number(units[0] === '?' || units[0] === upperUnit(text.charCodeAt(from)));
  if (n === 1) return state[0] ? from : -1;
  const last = n - 1;
  for (let i = from + 1; i < to; i += 1) {
    if (i - from >= n) counter.step(bits);
    const mask = segment.masks!.get(upperUnit(text.charCodeAt(i)));
    const any = segment.any!;
    let carry = 1;
    for (let w = 0; w < bits; w += 1) {
      const next = state[w]! >>> 31;
      state[w] = ((state[w]! << 1) | carry) & ((mask ? mask[w]! : 0) | any[w]!);
      carry = next;
    }
    if ((state[last >> 5]! >>> (last & 31)) & 1) return i - n + 1;
  }
  return -1;
}

/**
 * Whether ASCII `text` matches `pattern`, without case. The first segment must start the text and
 * the last must end it, unless a `*` is there; each segment between takes its first place after
 * the one before. A `*` matches any run, so the first place is always a right choice. The first
 * and last segments compare at most their own units. Each segment between searches from the end
 * of the one before, so each code unit of the text is read by one search at most (`findSegment`).
 */
function matchesPattern(pattern: Pattern, text: string, counter: RunCounter): boolean {
  const segments = pattern.segments;
  if (!pattern.star) {
    const only = segments[0];
    if (!only) return text.length === 0;
    return text.length === only.units.length && matchesAt(only, text, 0, counter);
  }
  let first = 0;
  let count = segments.length;
  let pos = 0;
  let end = text.length;
  if (!pattern.leading) {
    const head = segments[0]!;
    if (head.units.length > end || !matchesAt(head, text, 0, counter)) return false;
    pos = head.units.length;
    first = 1;
  }
  if (!pattern.trailing && count > first) {
    const tail = segments[count - 1]!;
    if (tail.units.length > end - pos) return false;
    if (!matchesAt(tail, text, end - tail.units.length, counter)) return false;
    end -= tail.units.length;
    count -= 1;
  }
  for (let i = first; i < count; i += 1) {
    const segment = segments[i]!;
    const at = findSegment(segment, text, pos, end, counter);
    if (at < 0) return false;
    pos = at + segment.units.length;
  }
  return true;
}

/** Whether text holds ASCII letters, ASCII digits, and U+0020 only. */
function isOrderedText(text: string): boolean {
  for (let i = 0; i < text.length; i += 1) {
    const c = text.charCodeAt(i);
    const letter = (c >= 65 && c <= 90) || (c >= 97 && c <= 122);
    if (!letter && !(c >= 48 && c <= 57) && c !== 32) return false;
  }
  return true;
}

/**
 * -1, 0, or 1 as ASCII `a` is before, equal to, or after `b`, by ASCII upper case and then by
 * length, in one pass with no copy: one step for each pair of code units that it can compare.
 */
function compareText(a: string, b: string, counter: RunCounter): number {
  const n = Math.min(a.length, b.length);
  counter.step(n);
  for (let i = 0; i < n; i += 1) {
    const x = upperUnit(a.charCodeAt(i));
    const y = upperUnit(b.charCodeAt(i));
    if (x !== y) return x < y ? -1 : 1;
  }
  return Math.sign(a.length - b.length);
}

/**
 * What stops a search at two numbers that the caller does not order, or undefined to compare them
 * as doubles. VLOOKUP and MATCH have no such check (design D3, `double-arithmetic`).
 */
export type NumberCheck = (a: number, b: number) => Stop | undefined;

/** The stop of a check for two values, when both are numbers. */
const checked = (check: NumberCheck | undefined, a: OperandValue, b: OperandValue) =>
  check && a.kind === 'number' && b.kind === 'number' ? check(a.value, b.value) : undefined;

/**
 * The index of the first key that equals `lookup`, -1 for none, or the value that stops. Each
 * code unit of the lookup text and of a text key counts as read before the check of its
 * characters. Two plain texts of different lengths are not equal, with no more read.
 */
function exactIndex(
  lookup: OperandValue,
  table: Table,
  across: boolean,
  context: FunctionContext,
  check?: NumberCheck
): number | Stop {
  const counter = context.counter;
  const key = lookup.kind === 'empty' ? { kind: 'string' as const, text: '' } : lookup;
  let pattern: Pattern | undefined;
  if (key.kind === 'string') {
    counter.step(key.text.length);
    const form = keyForm(key.text);
    if (form === 'locale') return unsupported('text-locale');
    if (form === 'pattern') pattern = compilePattern(key.text, counter);
  }
  let found = -1;
  let stop: Stop | undefined;
  const input = readKeys(table, across, context, (value, index) => {
    if (value.kind === 'empty' || value.kind !== key.kind) return true;
    if (value.kind === 'string' && key.kind === 'string') {
      counter.step(value.text.length);
      if (!isAsciiText(value.text)) {
        stop = unsupported('text-locale');
        return false;
      }
      const equal = pattern
        ? matchesPattern(pattern, value.text, counter)
        : value.text.length === key.text.length && compareText(value.text, key.text, counter) === 0;
      if (!equal) return true;
    } else if (value.kind === 'number' || value.kind === 'boolean') {
      stop = checked(check, value, key);
      if (stop) return false;
      if (value.value !== (key as typeof value).value) return true;
    } else return true;
    found = index;
    return false;
  });
  return input ?? stop ?? found;
}

/**
 * The index of the last key at or before `lookup` in the order of `descending`, -1 for none,
 * or the value that stops. Every key is read and checked.
 */
function approximateIndex(
  lookup: OperandValue,
  table: Table,
  across: boolean,
  descending: boolean,
  context: FunctionContext,
  check?: NumberCheck,
  collect?: (key: number, row: number) => void
): number | Stop {
  const counter = context.counter;
  if (lookup.kind === 'boolean') return unsupported('unsorted-lookup');
  if (lookup.kind === 'string') {
    counter.step(lookup.text.length);
    if (!isOrderedText(lookup.text)) return unsupported('text-locale');
  }
  let previous: OperandValue | undefined;
  let last = -1;
  let found = -1;
  let stop: Stop | undefined;
  const input = readKeys(table, across, context, (value, at) => {
    if (value.kind === 'empty') return true;
    // One type of key, of the type of the lookup value (an empty one takes the type of the keys).
    const type = lookup.kind === 'empty' ? (previous?.kind ?? value.kind) : lookup.kind;
    if (
      (value.kind !== 'number' && value.kind !== 'string') ||
      value.kind !== type ||
      (last >= 0 && at !== last + 1)
    ) {
      stop = unsupported('unsorted-lookup');
      return false;
    }
    if (value.kind === 'string') {
      counter.step(value.text.length);
      if (!isOrderedText(value.text)) {
        stop = unsupported('text-locale');
        return false;
      }
    }
    stop = previous && checked(check, previous, value);
    if (stop) return false;
    const order = (a: OperandValue, b: OperandValue) =>
      a.kind === 'string' && b.kind === 'string'
        ? compareText(a.text, b.text, counter)
        : Math.sign((a as { value: number }).value - (b as { value: number }).value);
    if (previous && order(previous, value) !== (descending ? 1 : -1)) {
      stop = unsupported('unsorted-lookup');
      return false;
    }
    const probe = lookup.kind === 'empty' ? { kind: 'string' as const, text: '' } : lookup;
    if (probe.kind === value.kind) {
      const side = order(value, probe);
      // A key at or below the lookup value stays there in both readings.
      if (descending ? side < 0 : side > 0) stop = checked(check, value, probe);
      if (stop) return false;
      if (descending ? side >= 0 : side <= 0) found = at;
    }
    if (value.kind === 'number') collect?.(value.value, at);
    previous = value;
    last = at;
    return true;
  });
  return input ?? stop ?? found;
}

/**
 * The index of the column whose key in the top row of `source` meets `lookup`, -1 for none, or the
 * value that stops: the leftmost equal key, or the last key at or below `lookup` when
 * `approximate`. HLOOKUP searches with it. The search reads only the top row. The caller refuses a
 * reference of several areas first.
 */
export function topRowIndex(
  lookup: OperandValue,
  source: StackValue,
  approximate: boolean,
  context: FunctionContext,
  check: NumberCheck
): number | Stop {
  const table = tableOf(source);
  if (!table) return notCalculated('HLOOKUP');
  return approximate
    ? approximateIndex(lookup, table, true, false, context, check)
    : exactIndex(lookup, table, true, context, check);
}

interface OrderedColumn {
  readonly keys: readonly number[];
  readonly rows: ReadonlyMap<number, number>;
  readonly first: number;
}

// A missing number in an evenly spaced column usually falls in the
// interval at its proportional position. Check both neighbors before using
// it. Rounding, unequal spacing and overflow can only send us to the
// same binary search as before. Exact keys use the row map instead.
function betweenKeys(column: OrderedColumn, value: number, counter: RunCounter) {
  const { keys, first } = column;
  const last = keys.length - 1;
  if (value < keys[0]!) return -1;
  if (value > keys[last]!) return first + last;
  counter.step();
  const index = Math.floor(((value - keys[0]!) / (keys[last]! - keys[0]!)) * last);
  if (index >= 0 && index < last && keys[index]! < value && value < keys[index + 1]!) {
    return first + index;
  }
  return first + lowerBound(keys, value, counter) - 1;
}

// VLOOKUP and ascending MATCH in x:f (CT_CellFormula, ECMA-376 Part 1,
// 18.3.1.40, 18.17.7.343 and 18.17.7.204) need the same ordered column.
// Keep only a complete, strictly increasing sequence of numbers for this
// pass. Each reader depends on every key, including gaps at either end.
// VLOOKUP reads its result cell separately, even on a hit.
function verticalIndex(
  lookup: OperandValue,
  table: Table,
  context: FunctionContext
): number | Stop {
  const { counter, shared } = context;
  const reader = context.references?.areas;
  if (
    lookup.kind !== 'number' ||
    table.kind !== 'reference' ||
    !reader ||
    !shared ||
    table.ref.sheet.length > 128
  ) {
    return approximateIndex(lookup, table, false, false, context);
  }
  const { sheet, areas } = table.ref;
  const area = areas[0]!;
  const { top, left, bottom } = area;
  const id = `VLOOKUP ${top},${left},${bottom},${sheet}`;
  shared.begin();
  const known = shared.result(id) as OrderedColumn | undefined;
  if (known) {
    counter.step();
    const row = known.rows.get(lookup.value) ?? betweenKeys(known, lookup.value, counter);
    reader.observe(sheet, { ...area, right: left });
    return row;
  }
  // readKeys charges one step per existing cell. Never size an index from the rectangle.
  const keys: number[] = [];
  const rows = new Map<number, number>();
  const at = approximateIndex(lookup, table, false, false, context, undefined, (key, row) => {
    keys.push(key);
    rows.set(key, row);
  });
  if (typeof at === 'number' && keys.length) {
    shared.keep(id, { first: rows.get(keys[0]!)!, keys, rows });
    shared.retain(keys.length * 3);
  }
  return at;
}

/**
 * VLOOKUP: the lookup value, the table, the column number, and the flag: TRUE when absent, and
 * FALSE when empty (the measured record, `VlookupEmptyFlag`, `VlookupEmptyFlagBetween`).
 */
const VLOOKUP_CALL = eager(
  3,
  4,
  (index): ArgumentKind => (index === 1 ? 'many' : 'one'),
  (args, context) => {
    const lookup = one(args[0]);
    const source = args[1]!;
    const col = one(args[2]);
    const flag =
      args.length < 4 ? undefined : args[3] === null ? booleanValue(false) : one(args[3]);
    const stop = stopOf([lookup, source, col, flag]);
    if (stop) return stop;
    const table = tableOf(source);
    if (!table) return notCalculated('VLOOKUP');
    const n = numberArg(col, context.counter);
    if (typeof n !== 'number') return n;
    if (n < 1) return errorValue('#VALUE!');
    const c = Math.trunc(n);
    if (c > table.cols) return errorValue('#REF!');
    const approximate = flag === undefined ? true : toLogical(flag as OperandValue);
    if (typeof approximate !== 'boolean') return approximate;
    const at = approximate
      ? verticalIndex(lookup as OperandValue, table, context)
      : exactIndex(lookup as OperandValue, table, false, context);
    if (typeof at !== 'number') return at;
    return at < 0 ? errorValue('#N/A') : valueAt(table, at, c - 1, context);
  }
);

/** MATCH: the lookup value, a line of keys, and the match type: 1 when absent, 0 when empty. */
const MATCH_CALL = eager(
  2,
  3,
  (index): ArgumentKind => (index === 1 ? 'many' : 'one'),
  (args, context) => {
    const lookup = one(args[0]);
    const source = args[1]!;
    // An empty match type is 0 (the measured record, `MatchEmptyType`).
    const type = args.length < 3 ? undefined : args[2] === null ? ZERO : one(args[2]);
    const stop = stopOf([lookup, source, type]);
    if (stop) return stop;
    const table = tableOf(source);
    if (!table) return notCalculated('MATCH');
    // A lookup-array of several rows and columns is #VALUE! (the measured record,
    // `MatchTwoDimensions`).
    if (table.rows > 1 && table.cols > 1) return errorValue('#VALUE!');
    let t = 1;
    if (type !== undefined) {
      const n = numberArg(type, context.counter);
      if (typeof n !== 'number') return n;
      // The integer part, and #VALUE! outside -1, 0, and 1: the measured record holds 2 for 0.5
      // and -0.5, and #VALUE! for 2, where 18.17.7.204 gives #NUM! (`MatchTypeHalf`,
      // `MatchTypeTwo`).
      t = Math.trunc(n);
      if (t !== -1 && t !== 0 && t !== 1) return errorValue('#VALUE!');
    }
    const across = table.rows === 1 && table.cols > 1;
    const at =
      t === 0
        ? exactIndex(lookup as OperandValue, table, across, context)
        : !across && t === 1
          ? verticalIndex(lookup as OperandValue, table, context)
          : approximateIndex(lookup as OperandValue, table, across, t === -1, context);
    if (typeof at !== 'number') return at;
    return at < 0 ? errorValue('#N/A') : numberResult(at + 1);
  }
);

/**
 * INDEX: a table, a row number, a column number, and an area number for a reference of several
 * areas, 1 when absent (18.17.7.166). An empty or absent number is 0: the whole row or column,
 * which the formula then reads by its parameter kind, as the implicit intersection where one
 * value is expected (`IndexZero2`, `IndexRowOnlyB9`, `IndexEmptyRow`). With only a row number, a
 * table of one row takes it as the column number (`IndexOneRow`).
 */
const INDEX: FunctionEntry = {
  ...eager(
    1,
    4,
    (index): ArgumentKind => (index === 0 ? 'many' : 'one'),
    (args, context) => {
      const source = args[0]!;
      const row = args.length < 2 || args[1] === null ? null : one(args[1]);
      const col = args.length > 2 && args[2] !== null ? one(args[2]) : null;
      const area = args.length > 3 && args[3] !== null ? one(args[3]) : null;
      const stop = stopOf([source, row, col, area]);
      if (stop) return stop;
      // ECMA-376 Part 1, 18.17.7.166. The array form requires at least one position.
      // An omitted fourth argument still selects the reference form.
      if (source.kind !== 'reference' && ((row === null && col === null) || args.length > 3))
        return notCalculated('INDEX');
      let value = source;
      if (source.kind === 'reference') {
        // An absent area-number is 1 (18.17.7.166).
        let k = 1;
        if (area !== null) {
          const n = positionArg(area, context.counter);
          if (typeof n !== 'number') return n;
          k = n;
        }
        if (k < 1 || k > source.areas.length) return errorValue('#REF!');
        value = { ...source, areas: [source.areas[k - 1]!] };
      }
      const table = tableOf(value);
      if (!table) return notCalculated('INDEX');
      let r = row === null ? 0 : positionArg(row, context.counter);
      if (typeof r !== 'number') return r;
      let c = col === null ? 0 : positionArg(col, context.counter);
      if (typeof c !== 'number') return c;
      if (args.length === 2 && table.rows === 1) [r, c] = [0, r];
      if (r > table.rows || c > table.cols) return errorValue('#REF!');
      return partOf(table, r, c, context.counter);
    }
  ),
  // `INDEX({"Apples","Lemons"},,2)`: an empty row number or column number (18.17.7.166).
  empty: 1,
};

const VLOOKUP: FunctionEntry = { ...VLOOKUP_CALL, empty: 3 };
const MATCH: FunctionEntry = { ...MATCH_CALL, empty: 2 };

/** The entries of the lookup group, by folded name. */
export const LOOKUP: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  ['VLOOKUP', VLOOKUP],
  ['INDEX', INDEX],
  ['MATCH', MATCH],
]);
