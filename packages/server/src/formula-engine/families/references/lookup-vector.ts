/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// LOOKUP (ECMA-376 Part 1, 18.17.7.202): the vector form and the array form.
//
// - The vector form searches lookup-vector, a reference of one row or one column, and gives the
//   value at the same position of result-vector, a reference of one row or one column of the
//   same size (18.17.7.202). The two vectors can have different orientations. A vector of
//   several rows and columns, a vector of several areas, an array in place of a reference, and
//   vectors of different sizes have no stated result (18.17.7.202 leaves the last unspecified):
//   not calculated.
// - The array form searches the first row of an array or a reference of one area with more
//   columns than rows, and the first column of any other, and gives the value at the same
//   position of the last row or column (18.17.7.202). One value is a 1x1 array (18.17.2.4).
//   A reference of several areas: not calculated.
// - The search is the approximate match of the first set (design D5): the keys are the existing
//   cells or the items of the line, read in order, one step each (`context.values` for a
//   reference). They must be all numbers or all texts, of the type of the lookup value, strictly
//   ascending, with no empty cell between them. Other keys, and a logical lookup value, give
//   `unsorted-lookup`, because 18.17.7.202 leaves keys that are not ascending unspecified. Texts
//   compare by their ASCII upper case ("Upper- and lowercase strings are equivalent"), and a text
//   outside ASCII letters, digits and U+0020 gives `text-locale`. The search reads every key.
// - The calls of one calculation pass read the same valid keys once (`SharedRanges`). A later call
//   finds its key with a binary search. It gives the same result and reports the same input. Keys
//   that stop a call are never kept.
// - Two numbers that differ as doubles and are equal at 15 significant digits, such as `=0.1+0.2`
//   and 0.3, have two orders (`number-order.ts`). Such a key above the lookup value, and two such
//   keys side by side, are not calculated.
// - The result is the last key that is less than or equal to the lookup value. A lookup value
//   below every key is #N/A. An empty lookup value is the text "", so with number keys it is #N/A.
// - The value of the result cell is read as VLOOKUP reads it (design D5): one cell of the
//   result line, read once, and an empty cell is the number 0.
// - Arguments stop the call as an operator's operands do (design D3): an unsupported argument
//   first, then the leftmost error.
import {
  errorValue,
  unsupported,
  type CalculatedValue,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../../formula/formula-values';
import type { RunCounter } from '../../engine-limits';
import type { ArrayValue, AreaReader, Reference, StackValue } from '../../evaluate';
import type { CellArea } from '../../source';
import {
  eager,
  type ArgumentKind,
  type FunctionContext,
  type FunctionEntry,
} from '../../functions/table';
import { undecidedOrder } from '../number-order';
import { notCalculated, one, stopOf } from './values';

const NAME = 'LOOKUP';
const ZERO: OperandValue = { kind: 'number', value: 0 };

/** One row or one column of a reference area or of an array, with its count of positions. */
type Line =
  | {
      readonly kind: 'reference';
      readonly ref: Reference;
      readonly area: Reference['areas'][number];
      readonly across: boolean;
      readonly length: number;
    }
  | {
      readonly kind: 'array';
      readonly items: readonly CalculatedValue[];
      readonly start: number;
      readonly stride: number;
      readonly length: number;
    };

/** A table of one area: a reference of one area or an array, with its size. */
interface Table {
  readonly value: Reference | ArrayValue;
  readonly rows: number;
  readonly cols: number;
}

function tableOf(value: StackValue): Table | undefined {
  if (value.kind === 'reference') {
    if (value.areas.length !== 1) return undefined;
    const a = value.areas[0]!;
    return { value, rows: a.bottom - a.top + 1, cols: a.right - a.left + 1 };
  }
  if (value.kind === 'array') return { value, rows: value.rows, cols: value.cols };
  if (value.kind === 'unsupported') return undefined;
  // One value is a 1x1 array (18.17.2.4). An empty value has no item: not a table.
  if (value.kind === 'empty') return undefined;
  return { value: { kind: 'array', rows: 1, cols: 1, items: [value] }, rows: 1, cols: 1 };
}

/** The first or the last row (`across`) or column of a table. */
function lineOf(table: Table, across: boolean, last: boolean): Line {
  const v = table.value;
  if (v.kind === 'reference') {
    const a = v.areas[0]!;
    const area: CellArea & { prefix?: string } = across
      ? { ...a, top: last ? a.bottom : a.top, bottom: last ? a.bottom : a.top }
      : { ...a, left: last ? a.right : a.left, right: last ? a.right : a.left };
    return { kind: 'reference', ref: v, area, across, length: across ? table.cols : table.rows };
  }
  if (across) {
    const row = last ? table.rows - 1 : 0;
    return {
      kind: 'array',
      items: v.items,
      start: row * table.cols,
      stride: 1,
      length: table.cols,
    };
  }
  const col = last ? table.cols - 1 : 0;
  return { kind: 'array', items: v.items, start: col, stride: table.cols, length: table.rows };
}

/** The line of a vector: one row or one column of a reference of one area, or undefined. */
function vectorOf(value: StackValue): Line | undefined {
  if (value.kind !== 'reference') return undefined;
  const table = tableOf(value);
  if (!table || (table.rows > 1 && table.cols > 1)) return undefined;
  return lineOf(table, table.rows === 1 && table.cols > 1, false);
}

/**
 * Visit the values of a line in order with their offsets: the existing cells of a reference,
 * one step each (`context.values`), or each array item, one step each before the read.
 */
function readLine(
  line: Line,
  context: FunctionContext,
  visit: (value: OperandValue, at: number) => boolean
): Unsupported | undefined {
  if (line.kind === 'reference') {
    const { area, across } = line;
    const part: StackValue = { kind: 'reference', sheet: line.ref.sheet, areas: [area] };
    return context.values(part, (value, row, col) =>
      visit(value, across ? col - area.left : row - area.top)
    );
  }
  for (let i = 0; i < line.length; i += 1) {
    context.counter.step();
    if (!visit(line.items[line.start + i * line.stride]!, i)) return undefined;
  }
  return undefined;
}

/** The value at offset `at` of a line, read once. An empty cell is the number 0. */
function valueAt(line: Line, at: number, context: FunctionContext): OperandValue | Unsupported {
  if (line.kind === 'array') return line.items[line.start + at * line.stride]!;
  const a = line.area;
  const row = line.across ? a.top : a.top + at;
  const col = line.across ? a.left + at : a.left;
  const cell = {
    top: row,
    bottom: row,
    left: col,
    right: col,
    ...(a.prefix ? { prefix: a.prefix } : {}),
  };
  let value: OperandValue = ZERO;
  const stop = context.values({ kind: 'reference', sheet: line.ref.sheet, areas: [cell] }, (v) => {
    value = v.kind === 'empty' ? ZERO : v;
    return false;
  });
  return stop ?? value;
}

const upperUnit = (c: number) => (c >= 97 && c <= 122 ? c - 32 : c);

/** Whether text holds ASCII letters, ASCII digits and U+0020 only (design D3). */
function isOrderedText(text: string): boolean {
  for (let i = 0; i < text.length; i += 1) {
    const c = text.charCodeAt(i);
    const letter = (c >= 65 && c <= 90) || (c >= 97 && c <= 122);
    if (!letter && !(c >= 48 && c <= 57) && c !== 32) return false;
  }
  return true;
}

/** -1, 0 or 1 by ASCII upper case and then length: one step for each pair it can compare. */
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

/** -1, 0 or 1 as `a` is before, equal to, or after `b`, two numbers or two texts. */
function order(a: OperandValue, b: OperandValue, counter: RunCounter): number {
  if (a.kind === 'string' && b.kind === 'string') return compareText(a.text, b.text, counter);
  return Math.sign((a as { value: number }).value - (b as { value: number }).value);
}

/** Whether two values are numbers whose order the two readings do not decide. */
const undecided = (a: OperandValue, b: OperandValue) =>
  a.kind === 'number' && b.kind === 'number' && undecidedOrder(a.value, b.value);

/** Valid keys of one line: one type, strictly ascending, side by side from the offset `first`. */
interface SortedKeys {
  readonly first: number;
  readonly keys: readonly OperandValue[];
}

/** The store of the pass with the name of a line in it, when the calls of a pass can share it. */
function sharedLine(line: Line, { shared, references }: FunctionContext) {
  const reader = references?.areas;
  if (line.kind !== 'reference' || !shared || !reader || line.ref.sheet.length > 128) return;
  const { top, left, bottom, right } = line.area;
  return {
    shared,
    reader,
    line,
    key: `${NAME} ${top},${left},${bottom},${right},${line.ref.sheet}`,
  };
}

/** The same answer as `approximate` over keys that an earlier call of the pass read in full. */
function search(
  probe: OperandValue,
  { first, keys }: SortedKeys,
  { reader, line }: { readonly reader: AreaReader; readonly line: Line & { kind: 'reference' } },
  counter: RunCounter
): number | Stop {
  counter.step();
  let low = 0;
  let high = keys.length;
  while (low < high) {
    counter.step();
    const mid = (low + high) >>> 1;
    if (order(keys[mid]!, probe, counter) <= 0) low = mid + 1;
    else high = mid;
  }
  const { ref, area, across } = line;
  // Only the first key above the lookup value can be equal to it at 15 digits.
  if (low < keys.length && undecided(keys[low]!, probe)) {
    const at = first + low;
    reader.observe(ref.sheet, area, area.top + (across ? 0 : at), area.left + (across ? at : 0));
    return notCalculated(NAME);
  }
  reader.observe(ref.sheet, area);
  return low ? first + low - 1 : -1;
}

/**
 * The offset of the last key at or below `lookup` in ascending keys, -1 for none, or the value
 * that stops. Every key is read and checked (design D5).
 */
function approximate(lookup: OperandValue, keys: Line, context: FunctionContext): number | Stop {
  const counter = context.counter;
  if (lookup.kind === 'boolean') return unsupported('unsorted-lookup');
  if (lookup.kind === 'string') {
    counter.step(lookup.text.length);
    if (!isOrderedText(lookup.text)) return unsupported('text-locale');
  }
  const probe: OperandValue = lookup.kind === 'empty' ? { kind: 'string', text: '' } : lookup;
  const place = sharedLine(keys, context);
  place?.shared.begin();
  const known = place?.shared.result(place.key) as SortedKeys | undefined;
  if (place && known) {
    const { kind } = known.keys[0]!;
    if (kind === probe.kind) return search(probe, known, place, counter);
    // An empty lookup value has no place between number keys, so it finds none.
    if (lookup.kind === 'empty' && kind === 'number') {
      counter.step();
      place.reader.observe(place.line.ref.sheet, place.line.area);
      return -1;
    }
  }
  const read: OperandValue[] | undefined = place && !known ? [] : undefined;
  let previous: OperandValue | undefined;
  let last = -1;
  let found = -1;
  let stop: Stop | undefined;
  const input = readLine(keys, context, (value, at) => {
    if (value.kind === 'empty') return true;
    // One type of key, of the type of the lookup value; an empty one takes the type of the keys.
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
    if (previous && undecided(previous, value)) {
      stop = notCalculated(NAME);
      return false;
    }
    if (previous && order(previous, value, counter) !== -1) {
      stop = unsupported('unsorted-lookup');
      return false;
    }
    if (probe.kind === value.kind) {
      if (order(value, probe, counter) <= 0) found = at;
      // A key at or below the lookup value stays there in both readings.
      else if (undecided(value, probe)) {
        stop = notCalculated(NAME);
        return false;
      }
    }
    previous = value;
    last = at;
    read?.push(value);
    return true;
  });
  if (place && read?.length && !input && !stop) {
    place.shared.keep(place.key, { first: last - read.length + 1, keys: read });
    place.shared.retain(read.length);
  }
  return input ?? stop ?? found;
}

/** LOOKUP: the lookup value, then a lookup vector and a result vector, or one array. */
export const LOOKUP: FunctionEntry = eager(
  2,
  3,
  (index): ArgumentKind => (index === 0 ? 'one' : 'many'),
  (args, context) => {
    const lookup = one(args[0]);
    const stop = stopOf(args);
    if (stop) return stop;
    let keys: Line | undefined;
    let results: Line | undefined;
    if (args.length === 3) {
      keys = vectorOf(args[1]!);
      results = vectorOf(args[2]!);
      if (!keys || !results || keys.length !== results.length) return notCalculated(NAME);
    } else {
      const table = tableOf(args[1]!);
      if (!table) return notCalculated(NAME);
      const across = table.cols > table.rows;
      keys = lineOf(table, across, false);
      results = lineOf(table, across, true);
    }
    const at = approximate(lookup as OperandValue, keys, context);
    if (typeof at !== 'number') return at;
    return at < 0 ? errorValue('#N/A') : valueAt(results, at, context);
  }
);
