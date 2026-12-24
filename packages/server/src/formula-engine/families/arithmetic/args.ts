/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The shared argument reads of the arithmetic family (server-workbook-calculation task 4.3). Each
// parameter that takes one value receives an operand, as the evaluator gives it (ECMA-376 Part 1,
// 18.17.2.4; design D4 of `workbook-formulas`): a reference gives its implicit intersection.
//
// - An unsupported argument stops the call first, and then the leftmost error, as an operator's
//   operands do (design D3). Only then does a call convert its arguments, left to right.
// - A number comes from `numberArg`: a logical value is 1 or 0, an empty value is 0, and a text
//   converts by D3. Each code unit of a text counts one step before the conversion reads it.
// - A call that the evidence does not decide gives `function-not-calculated` with its name: the
//   engine refuses it, and never gives a guessed value (design D7).
import {
  unsupported,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import {
  eager,
  numberArg,
  ONE,
  type FunctionArg,
  type FunctionContext,
  type FunctionEntry,
} from '../../functions/table';

/** A one-value argument as the evaluator gives it. */
export type One = OperandValue | Unsupported;

/** The refusal of a call that the evidence does not decide (design D7). */
export const refuse = (name: string): Unsupported => unsupported('function-not-calculated', name);

/** The first value that stops a call: an unsupported argument, then the leftmost error. */
export function stopOf(args: readonly FunctionArg[]): Stop | undefined {
  for (const arg of args) if (arg !== null && arg.kind === 'unsupported') return arg;
  for (const arg of args) if (arg !== null && arg.kind === 'error') return arg;
  return undefined;
}

/**
 * The numbers of the one-value arguments of a call, left to right, or the value that stops it.
 * An empty argument (`null`) is `undefined`: the entry reads it as omitted, with its default. Only
 * an entry with `empty` receives one, and each such entry states the evidence for that reading.
 */
export function numbersOf(
  args: readonly FunctionArg[],
  context: FunctionContext
): (number | undefined)[] | Stop {
  const stop = stopOf(args);
  if (stop) return stop;
  const numbers: (number | undefined)[] = [];
  for (const arg of args) {
    if (arg === null) {
      numbers.push(undefined);
      continue;
    }
    const n = numberArg(arg as One, context.counter);
    if (typeof n !== 'number') return n;
    numbers.push(n);
  }
  return numbers;
}

/**
 * An entry whose parameters each take one value: the call converts its arguments to numbers, and
 * `compute` gives the value from them. `compute` receives only the arguments that the call has, so
 * it sets the default of an omitted or empty argument itself.
 */
export function numeric(
  min: number,
  max: number,
  compute: (numbers: readonly (number | undefined)[], context: FunctionContext) => StackValue,
  empty?: number
): FunctionEntry {
  const entry = eager(min, max, ONE, (args, context) => {
    const numbers = numbersOf(args, context);
    return Array.isArray(numbers) ? compute(numbers, context) : numbers;
  });
  return empty === undefined ? entry : { ...entry, empty };
}

/** The largest integer below which each double is exact: 2^53. */
export const EXACT = 2 ** 53;
