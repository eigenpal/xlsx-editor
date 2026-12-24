/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The shape of the function table of the formula engine (design D5 of the change
// `workbook-formulas`, task 6.1). A function is one entry of a `Map` from its folded name: its
// argument counts, the kind of each parameter (18.17.2.4, design D4), and a call that takes its
// arguments one at a time, in the order that it asks for them. Each function group adds its entries in
// its own module, so a later task adds a group with no change to the evaluator.
import {
  toNumber,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../formula/formula-values';
import type { RunCounter } from '../engine-limits';
import type { ReferenceReader, StackValue } from '../evaluate';
import type { ParameterKind } from '../range-reads';

/**
 * The kind of a parameter (18.17.2.4, design D4):
 *
 * - `one`: one value. A reference gives its implicit intersection, and an array its first
 *   element; in an argument that takes several values, a value of several cells is
 *   `array-operation`.
 * - `many`: several values: a reference, an array, or one value, as the evaluator gives it.
 * - `own`: the kind of the argument that the call is in: several values there, else one value.
 *   `IF` and `IFERROR` return such a branch (design D5), so `SUM(IF(TRUE,A1:A3))` sums the range.
 * - `cell`: one value, and a reference gives its implicit intersection also in an argument that
 *   takes several values. The measured record decides this reading for the value of `IFERROR`
 *   (`SumIferrorRange`, design D5). An array there is as for `one`.
 */
export type ArgumentKind = ParameterKind | 'own' | 'cell';

/**
 * An argument as a function receives it, by the kind of its parameter. `null` is an empty
 * argument, such as the second one of `IF(A1,,1)`: only an entry with `empty` receives it.
 */
export type FunctionArg = StackValue | null;

/** What a function reads besides its arguments. */
export interface FunctionContext {
  /** Only a direct consumer can request part of an array. Positions start at one. */
  readonly arrayUse?:
    | { readonly kind: 'sum' }
    | { readonly kind: 'item'; readonly row: number; readonly col: number }
    | undefined;
  /** One draw at this call site. Only a seeded host run supplies it. */
  readonly sample?: ((offset: number) => number) | undefined;
  readonly rowFacts?: import('../families/aggregate/profile').AggregateProfile | undefined;
  readonly references?: ReferenceReader;
  readonly position?: import('../source').CellRef;
  /** The step count and the text count of the run. */
  readonly counter: RunCounter;
  /** Each value of a reference or an array, sparse, one step each (`range-reads.ts`). */
  readonly values: ReferenceReader['values'];
  /** The kind of the argument that the call is in. */
  readonly kind: ParameterKind;
  /** The now of the run, a serial date-time (18.17.4.1), when the caller gives one. */
  readonly now?: number;
  /** The scans that the conditional calls of one pass share. Absent when a call stands alone. */
  readonly shared?: import('../criteria/shared-ranges').SharedRanges;
  /** Validated x:calcPr/@calcMode (CT_CalcPr, 18.2.2) for this calculation. */
  readonly mode?: 'manual' | 'auto' | 'autoNoTable' | undefined;
}

/**
 * One call in progress. The evaluator asks `next` for an argument, evaluates it, and gives its
 * value to `take`, before it asks for the next one. So a function reads its arguments, and the
 * cells of each reference argument, in the order that it gives, and the evaluator evaluates no
 * argument after the value that stops the call (design D6, "Inputs").
 */
export interface FunctionCall {
  /** The index of the next argument to evaluate, or undefined when the call has its value. */
  next(): number | undefined;
  /** The value of the argument at `index`, as its parameter kind gives it. */
  take(index: number, value: FunctionArg): void;
  /** The value of the call, after `next` gives undefined. */
  value(): StackValue;
}

/** One entry of the function table (design D5). */
export interface FunctionEntry {
  /** How this entry can read a single array argument. Replacements must opt in. */
  readonly arrayInput?: 'sum' | 'item';
  /** This entry can reduce a result for a direct, known consumer. */
  readonly canProject?: true;
  /** The fewest and the most arguments. A call outside them is not calculated. */
  readonly min: number;
  readonly max: number;
  /**
   * The first index at which an empty argument is allowed, or absent when none is. A call with
   * an empty argument before it is not calculated.
   */
  readonly empty?: number;
  /** The arguments whose arithmetic and comparisons act on each position. */
  readonly elementwise?: readonly number[];
  /** The kind of the parameter at `index` (18.17.2.4). */
  kind(index: number): ArgumentKind;
  /**
   * A new call with `count` arguments. Each read counts its steps on `context.counter` before
   * the work.
   */
  start(count: number, context: FunctionContext): FunctionCall;
}

/**
 * An entry that evaluates each argument, in order, and then computes its value from all of
 * them. For a function whose arguments stop it as an operator's operands do (design D3): an
 * unsupported argument first, so each argument is read before the value is known.
 */
export function eager(
  min: number,
  max: number,
  kind: (index: number) => ArgumentKind,
  compute: (args: readonly FunctionArg[], context: FunctionContext) => StackValue
): FunctionEntry {
  return {
    min,
    max,
    kind,
    start(count, context) {
      const args: FunctionArg[] = [];
      return {
        next: () => (args.length < count ? args.length : undefined),
        take: (_index, value) => void args.push(value),
        value: () => compute(args, context),
      };
    },
  };
}

/** What one call does with each argument that it takes in order. */
export interface Fold {
  /** Take the next argument: undefined to go on, or the value that stops the call. */
  take(value: FunctionArg): Stop | undefined;
  /** The value of the call when no argument stopped it. */
  value(): StackValue;
}

/**
 * An entry that takes each argument in order, and reads it, such as the cells of a reference,
 * before the evaluator evaluates the next one. The first argument that stops the call ends it:
 * no later argument is evaluated, so each run reaches the same inputs (design D6, "Inputs").
 */
export function inOrder(
  min: number,
  max: number,
  kind: (index: number) => ArgumentKind,
  begin: (context: FunctionContext) => Fold
): FunctionEntry {
  return {
    min,
    max,
    kind,
    start(count, context) {
      const fold = begin(context);
      let taken = 0;
      let stop: Stop | undefined;
      return {
        next: () => (stop === undefined && taken < count ? taken : undefined),
        take(index, value) {
          taken = index + 1;
          stop = fold.take(value);
        },
        value: () => stop ?? fold.value(),
      };
    },
  };
}

/**
 * How a function of several values reads one value: a value to use, `skip`, or the value that
 * stops the call.
 */
export interface ValueRule<T extends number | boolean> {
  /** A value written in the argument list. */
  direct(value: OperandValue, context: FunctionContext): T | 'skip' | Stop;
  /** A value of an array or a reference. */
  inside(value: OperandValue): T | 'skip' | Stop;
}

/**
 * Each value of one argument, in order, by `rule`, or the value that stops the call. A reference
 * reads its existing cells only, one step each, and stops at its first unsupported input; a
 * reference or an array stops at its first value that stops, and takes no later position.
 */
export function scanArg<T extends number | boolean>(
  arg: FunctionArg,
  context: FunctionContext,
  rule: ValueRule<T>,
  visit: (value: T) => void
): Stop | undefined {
  // An entry with no `empty` receives no empty argument.
  if (arg === null) return undefined;
  if (arg.kind === 'unsupported') return arg;
  if (arg.kind !== 'reference' && arg.kind !== 'array') {
    // An empty result of IFERROR inside a list still denotes an empty cell. The measured
    // cases CountIferrorValue and AverageIferrorValue cover 18.17.7.52 and 18.17.7.18.
    const v = arg.kind === 'empty' ? rule.inside(arg) : rule.direct(arg, context);
    if (typeof v === 'object') return v;
    if (v !== 'skip') visit(v);
    return undefined;
  }
  let stop: Stop | undefined;
  const unsupported = context.values(arg, (value) => {
    const v = rule.inside(value);
    if (typeof v === 'object') {
      stop = v;
      return false;
    }
    if (v !== 'skip') visit(v);
    return true;
  });
  return unsupported ?? stop;
}

/**
 * A number of a value in a number context (design D3): a logical value is 1 or 0, an empty
 * value is 0, and a text converts by D3, each code unit one step before the conversion reads
 * it. An error or an unsupported value stops.
 */
export function numberArg(value: OperandValue | Unsupported, counter: RunCounter): number | Stop {
  if (value.kind === 'unsupported') return value;
  if (value.kind === 'string') counter.step(value.text.length);
  return toNumber(value);
}

/** Each parameter takes several values. */
export const MANY = (): ParameterKind => 'many';
/** Each parameter takes one value. */
export const ONE = (): ParameterKind => 'one';
