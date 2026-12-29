/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The arguments of the bond family. Every parameter is a number (ECMA-376 Part 1, 18.17.7.2 and the
// subclauses that follow it). Each argument converts in the order of the formula, as in a number
// context of the engine (`numberArg`): the first error or unsupported value is the result. An empty
// or omitted optional argument takes its default.
//
// Evidence order: a formula, an example or an error that a subclause states decides. The committed
// cases in `__tests__/measured-1900.test.ts` and `measured-1904.test.ts` decide what the text leaves
// open. A mode with neither is not calculated. `__tests__/measured-differences.test.ts` lists each
// recorded case where the family gives another result or none, with the reason.
import {
  errorValue,
  numberResult,
  unsupported,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../../formula/formula-values';
import type { RunCounter } from '../../engine-limits';
import type { StackValue } from '../../evaluate';
import {
  eager,
  numberArg,
  type ArgumentKind,
  type FunctionArg,
  type FunctionContext,
  type FunctionEntry,
} from '../../functions/table';
import { isMultiValue } from '../../range-reads';
import type { DateSystem } from './calendar';
import type { Basis } from './daycount';

/** A call that the family does not calculate: a mode with no matching evidence. */
export const notCalculated = (name: string): Unsupported =>
  unsupported('function-not-calculated', name);

/** The domain error of the family: #NUM!, which each subclause gives for an invalid argument. */
export const NUM = errorValue('#NUM!');

/** What a calculation of the family reads besides its numbers. */
export interface Env {
  readonly dates: DateSystem;
  readonly counter: RunCounter;
}

/** The numbers of a call: each argument in order, or undefined for an empty or omitted one. */
export type Numbers = readonly (number | undefined)[];

/**
 * One value of an optional argument, which takes the kind `many`. A reference of several cells is
 * #VALUE!, as the measured cases of each optional argument hold; 18.17.2.4 leaves a range to the
 * implementation. An array gives its first element (18.17.2.4).
 */
function optionalValue(arg: StackValue, context: FunctionContext): OperandValue | Unsupported {
  if (arg.kind === 'array') return arg.items[0]!;
  if (arg.kind !== 'reference') return arg;
  if (isMultiValue(arg) || !context.references) return errorValue('#VALUE!');
  return context.references.scalar(arg);
}

/** The numbers of the arguments, or the first value that stops the call. */
function numbersOf(
  args: readonly FunctionArg[],
  optional: ReadonlySet<number>,
  context: FunctionContext
): Numbers | Stop {
  const out: (number | undefined)[] = [];
  for (let i = 0; i < args.length; i += 1) {
    const arg = args[i]!;
    if (arg === null) {
      out.push(undefined);
      continue;
    }
    const value = optional.has(i)
      ? optionalValue(arg, context)
      : (arg as OperandValue | Unsupported);
    const n = numberArg(value, context.counter);
    if (typeof n !== 'number') return n;
    out.push(n);
  }
  return out;
}

/**
 * An entry of the family: `min` to `max` number arguments, the indexes of its optional arguments,
 * and a calculation that gives a number, or an error of the subclause. An empty argument is allowed
 * from the first optional index.
 */
export function bondEntry(
  name: string,
  min: number,
  max: number,
  optional: readonly number[],
  dates: DateSystem,
  compute: (n: Numbers, env: Env) => number | StackValue
): FunctionEntry {
  const optionals = new Set(optional);
  const kind = (index: number): ArgumentKind => (optionals.has(index) ? 'many' : 'one');
  const entry = eager(min, max, kind, (args, context) => {
    const n = numbersOf(args, optionals, context);
    if (!Array.isArray(n)) return n as Stop;
    // Settlement and maturity are serial days. Exclude an asset's
    // cost and include any coupon, issue and purchase dates.
    const offset = name === 'AMORDEGRC' || name === 'AMORLINC' ? 1 : 0;
    const count =
      name === 'ODDFPRICE' || name === 'ODDFYIELD'
        ? 4
        : name === 'ODDLPRICE' ||
            name === 'ODDLYIELD' ||
            name === 'PRICEMAT' ||
            name === 'YIELDMAT' ||
            name === 'ACCRINT'
          ? 3
          : 2;
    let gap = false;
    for (let i = offset; i < offset + count; i++) {
      const input = n[i];
      if (input === undefined) return NUM;
      const day = dates.input(input);
      if (day === 'range') return NUM;
      if (day === 'gap') gap = true;
      else n[i] = day;
    }
    if (gap) return notCalculated(name);
    const value = compute(n as Numbers, { dates, counter: context.counter });
    if (typeof value !== 'number') return value;
    if (name !== 'COUPNCD' && name !== 'COUPPCD') return numberResult(value);
    const serial = dates.output(value);
    if (serial === 'range') return NUM;
    return serial === 'gap' ? notCalculated(name) : numberResult(serial);
  });
  return optional.length === 0 ? entry : { ...entry, empty: Math.min(...optional) };
}

/** The serial day of a date argument, or null when it is outside the date system (18.17.4.1). */
export function dayOf(value: number | undefined, dates: DateSystem): number | null {
  if (value === undefined || !(value >= dates.first && value < dates.last + 1)) return null;
  return Math.floor(value);
}

/** The truncated frequency, or null when it is not 1, 2 or 4. */
export function frequencyOf(value: number | undefined): number | null {
  if (value === undefined) return null;
  const f = Math.trunc(value);
  return f === 1 || f === 2 || f === 4 ? f : null;
}

/** The truncated basis, 0 when it is empty or omitted, or null outside 0 to 4. */
export function basisOf(value: number | undefined): Basis | null {
  if (value === undefined) return 0;
  const b = Math.trunc(value);
  return b >= 0 && b <= 4 ? (b as Basis) : null;
}
