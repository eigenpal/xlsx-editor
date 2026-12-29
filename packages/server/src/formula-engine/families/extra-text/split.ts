/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// TEXTBEFORE, TEXTAFTER and TEXTSPLIT of the extra text family: extension names with no
// subclause in ECMA-376 Part 1. Each finds a delimiter in a text.
//
// - Each parameter takes one value (`single`); a value of several cells, such as a list of
//   delimiters, is `function-not-calculated` with the name.
// - `match_mode` 0 compares code units with case; 1 compares ASCII text without case, and other
//   text gives `text-locale` (design D5). Another mode is not calculated. An absent or empty
//   mode is 0.
// - An empty delimiter, an empty text, and two matches that overlap (such as "aa" in "aaa", or
//   one delimiter inside another) have no verified result: `function-not-calculated`.
// - TEXTBEFORE and TEXTAFTER take the match number `instance_num` of the delimiter, from the
//   left when it is above 0 and from the right when it is below 0. It is 1 when absent. 0 and a
//   magnitude above the length of the text are #VALUE!. An empty or fractional number is not
//   calculated, and so is `match_end` 1. When the text holds fewer matches, the value is
//   `if_not_found`, else #N/A. `if_not_found` is evaluated only then; an empty one, or an empty
//   cell, is not calculated.
// - TEXTSPLIT gives an array, so it gives its value only to an argument that takes several values,
//   as TRANSPOSE does. Where one value is expected, it is `function-not-calculated` and reads no
//   argument: no spill is placed. Each row delimiter ends a row and each column delimiter ends a
//   cell. With `ignore_empty` TRUE, an empty cell is dropped, and so is a row with no cell left.
//   A row shorter than the longest row takes `pad_with`, else #N/A, in each missing cell;
//   `pad_with` is evaluated only then. Each item counts one step before the array exists.
import { errorValue, type CalculatedValue, type Stop } from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import type { RunCounter } from '../../engine-limits';
import {
  MANY,
  type FunctionArg,
  type FunctionContext,
  type FunctionEntry,
} from '../../functions/table';
import { notCalculated, numberOf, textOf, written, type Arg } from '../text/args';
import {
  compared,
  firstStop,
  lastOnDemand,
  matchesOf,
  modeOf,
  settled,
  single,
  type Match,
  type Pending,
} from './args';

const NOT_FOUND = errorValue('#N/A');

/** The value of `if_not_found` or `pad_with`: absent is #N/A; empty is not calculated. */
function fallback(last: Arg | undefined, name: string): CalculatedValue | Stop {
  if (last === undefined) return NOT_FOUND;
  if (last === null || last.kind === 'empty') return notCalculated(name);
  return last;
}

/** The match number of TEXTBEFORE and TEXTAFTER: absent is 1. */
function instanceOf(arg: Arg | undefined, name: string, counter: RunCounter): number | Stop {
  if (arg === undefined) return 1;
  if (arg === null) return notCalculated(name);
  const n = numberOf(arg, counter);
  if (typeof n !== 'number') return n;
  return Number.isInteger(n) ? n : notCalculated(name);
}

/** TEXTBEFORE (`after` false) or TEXTAFTER (`after` true). */
function side(name: string, after: boolean): FunctionEntry {
  return {
    min: 2,
    max: 6,
    empty: 2,
    kind: MANY,
    start: lastOnDemand(name, 5, (raw, context): StackValue | Pending => {
      const { counter } = context;
      const args = raw.map((arg) => single(arg, context, name));
      const stop = firstStop(args);
      if (stop) return stop;
      const text = textOf(args[0]!, counter);
      const delimiter = textOf(args[1]!, counter);
      const instance = instanceOf(args[2], name, counter);
      const mode = modeOf(args[3], name, counter);
      const end = modeOf(args[4], name, counter);
      const converted = firstStop([text, delimiter, instance, mode, end]);
      if (converted) return converted;
      if (end === 1 || delimiter === '' || text === '') return notCalculated(name);
      const k = Math.abs(instance as number);
      if (k === 0 || k > (text as string).length) return errorValue('#VALUE!');
      const look = compared(text as string, [delimiter as string], mode as 0 | 1, counter);
      if (look.kind === 'unsupported') return look;
      const matches = matchesOf(look.text, look.delimiters, counter);
      if (matches === undefined) return notCalculated(name);
      if (matches.length < k) {
        return {
          kind: 'pending',
          settle: (last) => fallback(last, name),
        };
      }
      const m = matches[(instance as number) > 0 ? k - 1 : matches.length - k]!;
      const source = text as string;
      return written([after ? source.slice(m.end) : source.slice(0, m.start)], counter);
    }),
  };
}

export const TEXTBEFORE = side('TEXTBEFORE', false);
export const TEXTAFTER = side('TEXTAFTER', true);

/** The cells of each row of a split, before the padding. */
function rowsOf(text: string, matches: readonly Match[], skipEmpty: boolean): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let from = 0;
  const endRow = () => {
    if (!skipEmpty || row.length > 0) rows.push(row);
    row = [];
  };
  const cell = (to: number) => {
    const piece = text.slice(from, to);
    if (!skipEmpty || piece.length > 0) row.push(piece);
  };
  for (const m of matches) {
    cell(m.start);
    from = m.end;
    // Delimiter 0 is the column delimiter and delimiter 1 the row delimiter.
    if (m.which === 1) endRow();
  }
  cell(text.length);
  endRow();
  return rows;
}

const NAME = 'TEXTSPLIT';

/** The array of TEXTSPLIT, or `Pending` when a row needs `pad_with`. */
function split(raw: readonly FunctionArg[], context: FunctionContext): StackValue | Pending {
  const { counter } = context;
  const args = raw.map((arg) => single(arg, context, NAME));
  const stop = firstStop(args);
  if (stop) return stop;
  const text = textOf(args[0]!, counter);
  const column = textOf(args[1]!, counter);
  const rowArg = args[2];
  const row = rowArg === undefined || rowArg === null ? undefined : textOf(rowArg, counter);
  const skip = args[3] === undefined || args[3] === null ? 0 : numberOf(args[3], counter);
  const mode = modeOf(args[4], NAME, counter);
  const converted = firstStop([text, column, row, skip, mode]);
  if (converted) return converted;
  const source = text as string;
  if (source === '' || column === '' || row === '') return notCalculated(NAME);
  const delimiters = row === undefined ? [column as string] : [column as string, row as string];
  const look = compared(source, delimiters, mode as 0 | 1, counter);
  if (look.kind === 'unsupported') return look;
  const matches = matchesOf(look.text, look.delimiters, counter);
  if (matches === undefined) return notCalculated(NAME);
  // Each piece is written once: their code units are at most those of the text.
  counter.step(source.length);
  const rows = rowsOf(source, matches, skip !== 0);
  if (rows.length === 0) return notCalculated(NAME);
  let cols = 0;
  for (const r of rows) cols = Math.max(cols, r.length);
  // Each item of the array is one step before the array is allocated.
  counter.step(rows.length * cols);
  const ragged = rows.some((r) => r.length < cols);
  const build = (pad: CalculatedValue | undefined): StackValue => {
    const items: CalculatedValue[] = [];
    for (const r of rows) {
      for (const piece of r) items.push({ kind: 'string', text: piece });
      for (let c = r.length; c < cols; c += 1) items.push(pad!);
    }
    return { kind: 'array', rows: rows.length, cols, items };
  };
  if (!ragged) return build(undefined);
  const pending: Pending = {
    kind: 'pending',
    settle: (last) => {
      const pad = fallback(last, NAME);
      return pad.kind === 'unsupported' ? pad : build(pad);
    },
  };
  return pending;
}

/** TEXTSPLIT: an array, given only where several values are expected. */
export const TEXTSPLIT: FunctionEntry = {
  min: 2,
  max: 6,
  empty: 2,
  kind: MANY,
  start(count, context) {
    // Where one value is expected, the array has no place: no spill is placed.
    if (context.kind !== 'many') return settled(notCalculated(NAME));
    return lastOnDemand(NAME, 5, split)(count, context);
  },
};
