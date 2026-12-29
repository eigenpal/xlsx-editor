/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Argument reads that the engineering functions share (ECMA-376 Part 1, 18.17.7). Each read
// converts by the value semantics of the engine (`formula/formula-values.ts`, and D3 in
// `openspec/changes/workbook-formulas/design.md`), counts the code units of a text that it
// reads on the run counter before it reads them, and gives the value that stops the call.
import {
  toText,
  unsupported,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../../formula/formula-values';
import type { RunCounter } from '../../engine-limits';
import { numberArg, type FunctionArg } from '../../functions/table';

/** A one-value argument as the evaluator gives it for a parameter of kind `one`. */
export const one = (arg: FunctionArg) => arg as OperandValue | Unsupported;

/**
 * The value that stops a call before any conversion: an unsupported argument first, then the
 * leftmost error, as for the operands of an operator (`firstStop`). An omitted argument is `null`.
 */
export function firstStopOf(args: readonly FunctionArg[]): Stop | undefined {
  for (const arg of args) if (arg?.kind === 'unsupported') return arg;
  for (const arg of args) if (arg?.kind === 'error') return arg;
  return undefined;
}

/** A number of a one-value argument (`toNumber`). */
export const numberOf = (arg: FunctionArg, counter: RunCounter): number | Stop =>
  numberArg(one(arg), counter);

/**
 * A text of a one-value argument (`toText`): each code unit of a text is one step before the
 * read. A logical value and a number that is not an integer below 10^15 give `text-conversion`.
 */
export function textOf(arg: FunctionArg, counter: RunCounter): string | Stop {
  const value = one(arg);
  if (value.kind === 'unsupported') return value;
  if (value.kind === 'string') counter.step(value.text.length);
  return toText(value, counter);
}

/**
 * The refusal of a mode that this group does not calculate, with the name of the function as
 * its subject. It is never a guessed value, so the workbook keeps its stored result.
 */
export const notCalculated = (name: string): Unsupported =>
  unsupported('function-not-calculated', name);

/** Whether a value is a stop: an error value or an unsupported result. */
export const isStopValue = (value: unknown): value is Stop =>
  typeof value === 'object' &&
  value !== null &&
  ((value as Stop).kind === 'error' || (value as Stop).kind === 'unsupported');
