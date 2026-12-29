/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The argument rules that the scalar text family shares (server-workbook-calculation task 4.3).
//
// - Each parameter takes one value (18.17.2.4): the evaluator gives a reference its implicit
//   intersection, and an array its first item.
// - Arguments stop the call as an operator's operands do (design D3 of `workbook-formulas`): an
//   unsupported argument first, then the leftmost error. So each entry evaluates every argument
//   before it computes (`eager`).
// - A value converts to text by design D3 (`toText`): an integer below 10^15 writes its digits,
//   and every other number and each logical value is `text-conversion`.
// - Steps (design D6): each code unit that a call reads, writes or compares is one step, counted
//   on the run counter before the work. No loop or allocation takes its size from a count, a
//   position or another number of the formula before that number is bounded by text that exists
//   and by the step budget.
// - A written empty optional argument is the empty value (0, FALSE or ""), not the omitted one,
//   unless the syntax of the subclause lets it be absent there (`fixtures/calculated.json`:
//   `VlookupEmptyFlag`, `VlookupEmptyFlagBetween` and `MatchEmptyType`).
// - A mode that neither ECMA-376 nor a committed record covers gives `function-not-calculated`
//   with the name of the function: the engine does not calculate that call.
// - A text result longer than `MAX_TEXT` is `function-not-calculated`: 18.17.2.6 encourages
//   strings "at least as long as 32,767 characters", and no text states a longer cell value.
import {
  errorValue,
  unsupported,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../../formula/formula-values';
import type { RunCounter } from '../../engine-limits';
import type { StackValue } from '../../evaluate';
import { textArg } from '../../functions/text';
import { numberArg, type FunctionArg } from '../../functions/table';

/** A one-value argument, or an empty argument (`null`), as the evaluator gives it. */
export type Arg = OperandValue | Unsupported | null;

/** The one-value arguments of a call. */
export const ones = (args: readonly FunctionArg[]): Arg[] =>
  args.map((arg) => arg as OperandValue | Unsupported | null);

/** The first unsupported argument, then the leftmost error, or undefined (design D3). */
export function stopOf(args: readonly Arg[]): Stop | undefined {
  for (const arg of args) if (arg?.kind === 'unsupported') return arg;
  for (const arg of args) if (arg?.kind === 'error') return arg;
  return undefined;
}

/** The text of an argument by design D3; an empty argument is `""`. */
export function textOf(arg: Arg, counter: RunCounter): string | Stop {
  return arg === null ? '' : textArg(arg, counter);
}

/** The number of an argument by design D3; an empty argument is 0. */
export function numberOf(arg: Arg, counter: RunCounter): number | Stop {
  return arg === null ? 0 : numberArg(arg, counter);
}

/**
 * A count or a position: its integer part, toward zero, or `#VALUE!` below `least`. The rule is
 * the one of LEFT and MID (design D5): `fixtures/calculated.json` drops the fraction toward zero
 * (`LeftFraction`, `MidFraction`), and compares the bound first (`LeftNegativeFraction`).
 */
export function countOf(arg: Arg, least: number, counter: RunCounter): number | Stop {
  const n = numberOf(arg, counter);
  if (typeof n !== 'number') return n;
  return n < least ? errorValue('#VALUE!') : Math.trunc(n);
}

/** A text result: its code units are written once, one step each, before the result exists. */
export function written(parts: readonly string[], counter: RunCounter): StackValue {
  let total = 0;
  for (const part of parts) total += part.length;
  counter.step(total);
  return { kind: 'string', text: parts.length === 1 ? parts[0]! : parts.join('') };
}

/** The longest text result that the family writes, in code units (18.17.2.6). */
export const MAX_TEXT = 32767;

/** A text result of `name` whose length the arguments decide: refused above `MAX_TEXT`. */
export function writtenBy(name: string, parts: readonly string[], counter: RunCounter): StackValue {
  let total = 0;
  for (const part of parts) total += part.length;
  return total > MAX_TEXT ? notCalculated(name) : written(parts, counter);
}

/** Whether text holds ASCII code units only. Reads each code unit: the caller counts them. */
export function isAscii(text: string): boolean {
  for (let i = 0; i < text.length; i += 1) if (text.charCodeAt(i) > 127) return false;
  return true;
}

/** The refusal of a call whose mode has no evidence: the engine does not calculate it. */
export const notCalculated = (name: string): Unsupported =>
  unsupported('function-not-calculated', name);

/** The refusal of a text whose result depends on the locale (design D5, `text-locale`). */
export const textLocale = (): Unsupported => unsupported('text-locale');
