/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The argument rules that the extra text family shares. The family holds extension names that
// ECMA-376 Part 1 does not define. So each rule below is a bounded reading that the family
// prepares for an explicit profile, and every mode with no evidence is refused.
//
// - Each parameter takes several values (`many`), so the evaluator gives a reference or an array
//   as it is. A value of one cell is read as one value. A value of several cells in a parameter
//   of one value has no verified result: an extension name can lift its call over an array, and
//   that array needs spill ownership. So the call is `function-not-calculated` with its name,
//   and no cell of that value is read. The first item of 18.17.2.4 is never used in its place.
// - Arguments stop the call as the scalar text family does (design D3 of `workbook-formulas`):
//   an unsupported argument first, then the leftmost error.
// - A value converts to text by design D3 (`toText`), and to a number by D3 (`numberArg`).
// - A text result longer than 32767 code units is not calculated: 18.17.2.6 encourages support
//   of strings "at least as long as 32,767 characters", and no record gives a longer result.
// - Steps (design D6): each code unit that a call reads, writes or compares is one step, counted
//   before the work. No loop or allocation takes its size from a number of the formula before
//   that number is bounded by text that exists and by the step budget.
import {
  asciiUpper,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../../formula/formula-values';
import type { RunCounter } from '../../engine-limits';
import type { StackValue } from '../../evaluate';
import type { FunctionArg, FunctionCall, FunctionContext } from '../../functions/table';
import { isMultiValue } from '../../range-reads';
import { isAscii, notCalculated, numberOf, textLocale, type Arg } from '../text/args';

/** The longest text result that the family writes (18.17.2.6). */
export { MAX_TEXT } from '../text/args';

const EMPTY: OperandValue = Object.freeze({ kind: 'empty' });

/**
 * The one value of an argument whose parameter takes several values: a reference or an array of
 * one cell gives that cell, and a value of several cells is `function-not-calculated` with
 * `name`. A reference cell is read through `context.values`, one step, so a connected run
 * records the read. A cell with no value is the empty value.
 */
export function single(arg: FunctionArg, context: FunctionContext, name: string): Arg {
  if (arg === null) return null;
  if (arg.kind !== 'reference' && arg.kind !== 'array') return arg;
  if (isMultiValue(arg)) return notCalculated(name);
  let value = EMPTY;
  const input = context.values(arg, (v) => {
    value = v;
  });
  return input ?? value;
}

/** The first unsupported value, then the leftmost error, or undefined (design D3). */
export function firstStop(values: readonly unknown[]): Stop | undefined {
  let error: Stop | undefined;
  for (const value of values) {
    if (typeof value !== 'object' || value === null || !('kind' in value)) continue;
    if (value.kind === 'unsupported') return value as Unsupported;
    if (value.kind === 'error' && error === undefined) error = value as Stop;
  }
  return error;
}

/**
 * A match mode of 0 or 1, from an argument: absent or empty is 0, as the default and the empty
 * value 0 agree. Another number is `function-not-calculated` with `name`.
 */
export function modeOf(arg: Arg | undefined, name: string, counter: RunCounter): 0 | 1 | Stop {
  if (arg === undefined || arg === null) return 0;
  const n = numberOf(arg, counter);
  if (typeof n !== 'number') return n;
  if (n === 0 || n === 1) return n;
  return notCalculated(name);
}

/**
 * The text and the delimiters that a search compares. Mode 0 compares code units with case.
 * Mode 1 compares ASCII text without case; text outside ASCII gives `text-locale` (design D5),
 * as SEARCH does. Each code unit is read once and written once.
 */
export function compared(
  text: string,
  delimiters: readonly string[],
  mode: 0 | 1,
  counter: RunCounter
): { kind: 'compared'; text: string; delimiters: string[] } | Unsupported {
  if (mode === 0) return { kind: 'compared', text, delimiters: [...delimiters] };
  let units = text.length;
  for (const d of delimiters) units += d.length;
  counter.step(units);
  if (!isAscii(text) || delimiters.some((d) => !isAscii(d))) return textLocale();
  counter.step(units);
  return { kind: 'compared', text: asciiUpper(text), delimiters: delimiters.map(asciiUpper) };
}

/**
 * Each position where `delimiter` starts in `text`, overlaps included, from the left. The scan
 * compares at most the length of `delimiter` at each position: that bound is counted before the
 * scan. `delimiter` is not empty.
 */
export function positions(text: string, delimiter: string, counter: RunCounter): number[] {
  const m = delimiter.length;
  const out: number[] = [];
  if (text.length < m) return out;
  counter.step((text.length - m + 1) * m);
  for (let at = text.indexOf(delimiter); at !== -1; at = text.indexOf(delimiter, at + 1))
    out.push(at);
  return out;
}

/** One match of a delimiter: its start, its end, and which delimiter it is. */
export interface Match {
  readonly start: number;
  readonly end: number;
  readonly which: number;
}

/**
 * The matches of each delimiter in `text`, in order of their start, or undefined when two of
 * them overlap. Two matches that overlap, such as "aa" in "aaa", or a match of one delimiter
 * inside a match of another, have no verified reading: the caller refuses them.
 */
export function matchesOf(
  text: string,
  delimiters: readonly string[],
  counter: RunCounter
): Match[] | undefined {
  const all: Match[] = [];
  delimiters.forEach((d, which) => {
    for (const start of positions(text, d, counter))
      all.push({ start, end: start + d.length, which });
  });
  counter.step(all.length);
  all.sort((a, b) => a.start - b.start || a.which - b.which);
  for (let i = 1; i < all.length; i += 1) if (all[i]!.start < all[i - 1]!.end) return undefined;
  return all;
}

/** A call that has its value now and reads no argument. */
export const settled = (value: StackValue): FunctionCall => ({
  next: () => undefined,
  take: () => undefined,
  value: () => value,
});

/**
 * The value of a call that needs one more argument, the last one, only for this value: the
 * evaluator evaluates that argument only when `pending` asks for it.
 */
export interface Pending {
  readonly kind: 'pending';
  /** The value, with the last argument, or `undefined` when the call has no such argument. */
  readonly settle: (last: Arg | undefined) => StackValue;
}

/**
 * A call that evaluates each argument but the last one, in order, and then computes. When the
 * computation gives `Pending` and the call has its last argument, the evaluator evaluates that
 * argument then, and only then. So an error in an argument that the value does not need does not
 * stop the call. `last` is the index of that argument; `name` refuses a value of several cells.
 */
export function lastOnDemand(
  name: string,
  last: number,
  compute: (args: readonly FunctionArg[], context: FunctionContext) => StackValue | Pending
): (count: number, context: FunctionContext) => FunctionCall {
  return (count, context) => {
    const args: FunctionArg[] = [];
    const first = Math.min(count, last);
    let value: StackValue | Pending | undefined;
    let tail: { readonly arg: FunctionArg } | undefined;
    const decided = (): StackValue | Pending => (value ??= compute(args, context));
    return {
      next() {
        if (args.length < first) return args.length;
        if (decided().kind === 'pending' && count > last && tail === undefined) return last;
        return undefined;
      },
      take(index, arg) {
        if (index < last) args.push(arg);
        else tail = { arg };
      },
      value() {
        const v = decided();
        if (v.kind !== 'pending') return v;
        return v.settle(tail === undefined ? undefined : single(tail.arg, context, name));
      },
    };
  };
}
