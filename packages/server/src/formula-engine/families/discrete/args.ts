/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The arguments of the discrete family (server task 4.4). Each parameter takes one value
// (18.17.2.4), so a reference gives its implicit intersection.
//
// - An unsupported argument stops the call first, then the leftmost error, before any argument
//   converts (design D3 of `workbook-formulas`).
// - A number argument converts in a number context (D3): a logical value is 1 or 0, an empty
//   value is 0, and a text of digits is its number, each code unit one step. A count that its
//   subclause states "truncated to integer" truncates toward zero. A count such as 0.57*100,
//   whose double and 15-digit decimal have different integer parts, is not calculated
//   (`integer-part.ts`).
// - A cumulative-flag is a logical value (D3): a number is TRUE unless it is 0, an empty value is
//   FALSE, and a text is `text-conversion`.
import {
  errorValue,
  toLogical,
  unsupported,
  type ErrorValue,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import type { FunctionArg, FunctionContext, FunctionEntry } from '../../functions';
import { ONE, eager, numberArg } from '../../functions/table';
import { integerPart } from '../integer-part';

export const NUM: ErrorValue = errorValue('#NUM!');

/** The value of a call that the family does not calculate. */
export const notCalculated = (name: string): Unsupported =>
  unsupported('function-not-calculated', name);

/** The integer parts of the counts of a call, or undefined when one is not definite. */
export function wholes<T extends readonly number[]>(
  counts: T
): { [K in keyof T]: number } | undefined {
  const parts = counts.map(integerPart);
  return parts.includes(undefined) ? undefined : (parts as { [K in keyof T]: number });
}

/** What the arguments of one call convert to: a number or a logical value for each. */
export type ArgumentType = 'number' | 'flag';

/**
 * The entry of `name`: its arguments convert, in order, by `types`, and `compute` gives the value
 * from the converted values.
 */
export function discreteEntry(
  types: readonly ArgumentType[],
  compute: (values: readonly (number | boolean)[], context: FunctionContext) => StackValue
): FunctionEntry {
  return eager(types.length, types.length, ONE, (args, context) => {
    const stop = argumentStop(args);
    if (stop) return stop;
    const values: (number | boolean)[] = [];
    for (let i = 0; i < types.length; i += 1) {
      const value = args[i] as OperandValue;
      const converted = types[i] === 'flag' ? toLogical(value) : numberArg(value, context.counter);
      if (typeof converted === 'object') return converted;
      values.push(converted);
    }
    return compute(values, context);
  });
}

/** The first unsupported argument, then the leftmost error. */
function argumentStop(args: readonly FunctionArg[]): Stop | undefined {
  let error: ErrorValue | undefined;
  for (const arg of args) {
    if (arg === null) continue;
    if (arg.kind === 'unsupported') return arg;
    if (arg.kind === 'error' && !error) error = arg;
  }
  return error;
}
