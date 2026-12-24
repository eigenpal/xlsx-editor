/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// VALUETOTEXT and ARRAYTOTEXT of the extra text family: extension names with no subclause in
// ECMA-376 Part 1. They write values as text, in a concise format (0) or a strict format (1).
//
// - A value writes its text by design D3: a text is itself, an integer below 10^15 writes its
//   digits, and every other number and each logical value is `text-conversion`. The strict
//   format writes a text between quotation marks (U+0022), each quotation mark inside it doubled,
//   as a string constant of 18.17.2.1 is written.
// - An error value and an empty cell can be written as text in these formats, but no record
//   gives that text: `function-not-calculated` with the name, also for an error item.
// - The format is 0 when absent or empty, as the default and the empty value 0 agree. Another
//   number is not calculated.
// - VALUETOTEXT takes one value (`single`).
// - ARRAYTOTEXT takes an array, a reference of one area, or one value as a 1x1 array
//   (18.17.2.4). The separators between items depend on the locale, so the caller names them in
//   `ArrayTextProfile`; with no profile, ARRAYTOTEXT gives `text-locale` and reads no argument.
//   The concise format puts `concise` between all items, row by row. The strict format writes
//   `{`, the rows with `row` between them, each row with `column` between its items, and `}`.
//   Each item is one step before the items are allocated; a reference reads its existing cells,
//   one step each, and a cell that does not exist is an empty cell.
// - A result above 32767 code units is `function-not-calculated` (18.17.2.6 guidance).
import {
  toText,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../../formula/formula-values';
import { properties } from '../fields/metadata';
import type { RunCounter } from '../../engine-limits';
import type { StackValue } from '../../evaluate';
import { eager, MANY, type FunctionContext, type FunctionEntry } from '../../functions/table';
import { notCalculated, textLocale, written } from '../text/args';
import { MAX_TEXT, modeOf, settled, single } from './args';

/** The separators of ARRAYTOTEXT in a locale, given by the caller. */
export interface ArrayTextProfile {
  /** Between the items of the concise format, such as ", ". */
  readonly concise: string;
  /** Between the items of a row in the strict format, such as ",". */
  readonly column: string;
  /** Between the rows of the strict format, such as ";". */
  readonly row: string;
}

/** The longest separator of a profile, in code units. */
const MAX_SEPARATOR = 8;

/** Whether `profile` is complete and bounded; throws a `TypeError` for the first defect. */
export function checkArrayText(profile: ArrayTextProfile): ArrayTextProfile {
  for (const key of ['concise', 'column', 'row'] as const) {
    const s = profile[key];
    if (typeof s !== 'string' || s.length < 1 || s.length > MAX_SEPARATOR || s.includes('"'))
      throw new TypeError(`array text ${key}`);
  }
  if (profile.column === profile.row) throw new TypeError('array text column and row');
  return Object.freeze({ concise: profile.concise, column: profile.column, row: profile.row });
}

/** The text of one value in a format, or the value that stops the call. */
function textOfValue(
  value: OperandValue,
  strict: boolean,
  name: string,
  counter: RunCounter
): string | Stop {
  if (value.kind === 'error' || value.kind === 'empty') return notCalculated(name);
  const text = toText(value, counter);
  if (typeof text !== 'string' || !strict || value.kind !== 'string') return text;
  // Each code unit is read once to find the quotation marks.
  counter.step(text.length);
  return `"${text.replaceAll('"', '""')}"`;
}

export const VALUETOTEXT: FunctionEntry = {
  ...eager(1, 2, MANY, (args, context) => {
    const NAME = 'VALUETOTEXT';
    const argument = single(args[0]!, context, NAME) as OperandValue | Unsupported;
    const display = properties(argument)?.display;
    const value: OperandValue | Unsupported =
      display === undefined ? argument : { kind: 'string', text: display };
    const format = args.length > 1 ? single(args[1]!, context, NAME) : undefined;
    if (value.kind === 'unsupported') return value;
    if (format?.kind === 'unsupported') return format;
    if (value.kind === 'error') return notCalculated(NAME);
    // An error format comes after each refusal of the value (design D3).
    const mode = modeOf(format, NAME, context.counter);
    const text = textOfValue(value, mode === 1, NAME, context.counter);
    if (typeof text !== 'string') return text;
    if (typeof mode !== 'number') return mode;
    if (text.length > MAX_TEXT) return notCalculated(NAME);
    return written([text], context.counter);
  }),
  empty: 1,
};

/** The items of the array argument of ARRAYTOTEXT, row by row, or the value that stops. */
function itemsOf(
  source: StackValue,
  context: FunctionContext,
  name: string
): { rows: number; cols: number; items: readonly (OperandValue | undefined)[] } | Stop {
  if (source.kind === 'unsupported') return source;
  if (source.kind === 'array') {
    context.counter.step(source.items.length);
    return { rows: source.rows, cols: source.cols, items: source.items };
  }
  if (source.kind !== 'reference') {
    context.counter.step();
    return { rows: 1, cols: 1, items: [source] };
  }
  if (source.areas.length !== 1) return notCalculated(name);
  const a = source.areas[0]!;
  const rows = a.bottom - a.top + 1;
  const cols = a.right - a.left + 1;
  context.counter.step(rows * cols);
  const items = new Array<OperandValue | undefined>(rows * cols);
  const input = context.values(source, (value, row, col) => {
    items[(row - a.top) * cols + (col - a.left)] = value;
  });
  return input ?? { rows, cols, items };
}

/** ARRAYTOTEXT with the separators of `profile`. */
function arrayToText(profile: ArrayTextProfile): FunctionEntry {
  const NAME = 'ARRAYTOTEXT';
  const entry = eager(1, 2, MANY, (args, context) => {
    const format = args.length > 1 ? single(args[1]!, context, NAME) : undefined;
    if (format?.kind === 'unsupported') return format;
    const found = itemsOf(args[0]!, context, NAME);
    if ('kind' in found) return found;
    // An error format comes after each refusal of an item (design D3).
    const mode = modeOf(format, NAME, context.counter);
    const strict = mode === 1;
    const parts: string[] = strict ? ['{'] : [];
    let units = strict ? 2 : 0;
    for (let i = 0; i < found.items.length; i += 1) {
      const item: OperandValue = found.items[i] ?? { kind: 'empty' };
      const text = textOfValue(item, strict, NAME, context.counter);
      if (typeof text !== 'string') return text;
      if (i > 0) {
        const separator = !strict
          ? profile.concise
          : i % found.cols === 0
            ? profile.row
            : profile.column;
        parts.push(separator);
        units += separator.length;
      }
      parts.push(text);
      units += text.length;
      if (units > MAX_TEXT) return notCalculated(NAME);
    }
    if (typeof mode !== 'number') return mode;
    if (strict) parts.push('}');
    return written(parts, context.counter);
  });
  return { ...entry, empty: 1 };
}

/** ARRAYTOTEXT: with no profile, the separators are not known: `text-locale`, no argument read. */
export function arrayToTextEntry(profile: ArrayTextProfile | undefined): FunctionEntry {
  if (profile !== undefined) return arrayToText(checkArrayText(profile));
  return {
    min: 1,
    max: 2,
    empty: 1,
    kind: MANY,
    start: () => settled(textLocale()),
  };
}
