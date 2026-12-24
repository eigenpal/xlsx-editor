/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// What the entries of the calendar family share (server task 4.3): the options of the family,
// the order in which an argument stops a call, and the refusal of a call that the family does
// not calculate.
//
// - An error or an unsupported argument stops a call as an operator's operand does (design D3
//   of `workbook-formulas`): an unsupported argument first, then the leftmost error, before any
//   argument converts. Each entry evaluates all of its arguments (`eager`), and a reference that
//   gives several values (holidays) is read after the one-value arguments convert.
// - A call that the family does not calculate gives `function-not-calculated` with its name, as
//   the function table gives a call outside it: no guessed value.
import {
  errorValue,
  unsupported,
  type ErrorValue,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import type { ArgumentKind, FunctionArg, FunctionContext, FunctionEntry } from '../../functions';
import { eager } from '../../functions/table';
import type { Calendar, NoDay } from './serial';
import type { DateTextReader } from './text-dates';

/** The options of the calendar family. */
export interface CalendarOptions {
  /**
   * The date system and the conformance class of the workbook (ECMA-376 Part 1, 18.17.4.1, and
   * Part 4, 15.3.4). With none, no entry of the family calculates: each call gives
   * `function-not-calculated` before it evaluates an argument.
   */
  readonly calendar?: Calendar;
  /**
   * Reads a date or time text that is not one of the lexical forms of 18.17.4, by an explicit
   * locale of the caller. With none, such a text is `text-conversion`.
   */
  readonly readDateText?: DateTextReader;
}

/** What each call of the family reads besides its arguments. */
export interface CalendarEnv {
  readonly calendar: Calendar;
  readonly readDateText?: DateTextReader;
}

/** The value of a call that the family does not calculate. */
export const notCalculated = (name: string): Unsupported =>
  unsupported('function-not-calculated', name);

export const NUM: ErrorValue = errorValue('#NUM!');
export const VALUE: ErrorValue = errorValue('#VALUE!');

/** The value of a day that the calendar cannot give: `#NUM!` out of range, a refusal in a gap. */
export const noDay = (name: string, why: NoDay): Stop =>
  why === 'gap' ? notCalculated(name) : NUM;

/** The one-value argument at `index`: absent, or one value. */
export const one = (arg: FunctionArg | undefined) =>
  arg === undefined || arg === null ? undefined : (arg as OperandValue | Unsupported);

/**
 * The value that stops a call before any argument converts: the first unsupported argument,
 * then the leftmost error. A reference or an array argument stops later, as it is read.
 */
export function argumentStop(args: readonly FunctionArg[]): Stop | undefined {
  let error: ErrorValue | undefined;
  for (const arg of args) {
    if (arg === null) continue;
    if (arg.kind === 'unsupported') return arg;
    if (arg.kind === 'error' && !error) error = arg;
  }
  return error;
}

/** The shape of one entry of the family: its argument counts, empties and kinds. */
export interface EntryShape {
  readonly min: number;
  readonly max: number;
  readonly empty?: number;
  readonly kind: (index: number) => ArgumentKind;
}

/** The entry of `name`, or one that refuses each call when there is no calendar. */
export function calendarEntry(
  name: string,
  shape: EntryShape,
  env: CalendarEnv | undefined,
  compute: (args: readonly FunctionArg[], context: FunctionContext, env: CalendarEnv) => StackValue
): FunctionEntry {
  const base = eager(shape.min, shape.max, shape.kind, (args, context) =>
    env ? compute(args, context, env) : notCalculated(name)
  );
  const entry: FunctionEntry = {
    ...base,
    ...(shape.empty === undefined ? {} : { empty: shape.empty }),
    start(count, context) {
      // With no calendar, the call has its value before it evaluates an argument.
      if (!env)
        return { next: () => undefined, take: () => undefined, value: () => notCalculated(name) };
      return base.start(count, context);
    },
  };
  return entry;
}
