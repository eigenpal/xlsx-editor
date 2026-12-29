/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The shared argument reads of the distributions family (server-workbook-calculation task 4.4).
// Each parameter that takes one value receives an operand, as the evaluator gives it (ECMA-376
// Part 1, 18.17.2.4; design D4 of `workbook-formulas`): a reference gives its implicit
// intersection.
//
// - An unsupported argument stops the call first, and then the leftmost error, as an operator's
//   operands do (design D3). Only then does a call convert its arguments, left to right.
// - A number comes from `numberArg` (design D3): a logical value is 1 or 0, an empty value is 0,
//   and each code unit of a text counts one step before the conversion reads it. A logical
//   argument comes from `toLogical` (design D3): a text there depends on the locale.
// - A call that the evidence does not decide gives `function-not-calculated` with its name: the
//   engine refuses it, and never gives a guessed value (design D7).
import {
  toLogical,
  unsupported,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../../formula/formula-values';
import { numberArg, type FunctionArg, type FunctionContext } from '../../functions/table';
import { integerPart } from '../integer-part';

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
 * An empty argument (`null`) is `undefined`: the entry reads it as omitted, with its default.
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

/** The logical value of a one-value argument, or the value that stops the call (design D3). */
export function logicalOf(arg: FunctionArg): boolean | Stop {
  if (arg === null) return false;
  if (arg.kind === 'unsupported') return arg;
  return toLogical(arg as OperandValue);
}

/**
 * An argument "truncated to an integer", as the cited subclauses state: degrees of freedom, tails
 * or a test type. Undefined when the integer part is not definite (`integer-part.ts`), as for
 * 0.57*100: the call is then refused.
 */
export const degrees = integerPart;

/**
 * The upper bound of a degrees-of-freedom argument in 18.17.7.36, 18.17.7.37, 18.17.7.118 and
 * 18.17.7.121: 10^10.
 */
export const DEGREES_LIMIT = 1e10;
