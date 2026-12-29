/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The values of the sample and regression functions of ECMA-376 Part 1, 18.17.7: how each
// function reads one value, the bounded lists of numbers that it keeps, and exact sums. Every
// kept number and every pass over the numbers counts on the run counter before the work. A
// value converts by the semantics of the engine (`formula/formula-values.ts`, and D3 in
// `openspec/changes/workbook-formulas/design.md`).
//
// - A value written in the argument list, a value inside a reference, and a value inside an
//   array can count differently. Each subclause states its own rule, so each function gives
//   its readings (`Rules`).
// - A reference reads its existing cells only, one step each (`range-reads.ts`), and stops at
//   its first unsupported input. A reading that stops ends the scan of the argument.
// - A list keeps one double for each number that a scan keeps, one step each before the push,
//   so its length never passes the steps that the run allowed. No list is sized from a number
//   that a formula or a cell gives, such as the size of a range.
// - A grid keeps the position of each kept value too, so two arguments can pair their values
//   by position. The positions of a reference come in sheet order (row, then column), so they
//   increase; a grid that receives them in another order is not calculated.
import {
  unsupported,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import type { RunCounter } from '../../engine-limits';
import {
  inOrder,
  MANY,
  numberArg,
  type ArgumentKind,
  type FunctionArg,
  type FunctionContext,
  type FunctionEntry,
} from '../../functions/table';
import { subjectText } from '../../reasons';
import { shapeOf } from '../matrix/read';
import { lightSteps } from '../matrix/weights';
import { Moments } from '../reductions/binary';

/** The result of a call that the engine does not calculate: no evidence decides the mode. */
export const notCalculated = (name: string): Unsupported =>
  unsupported('function-not-calculated', subjectText(name));

/** How one value counts: a number to keep, `skip`, or the value that stops the call. */
export type Reading = number | 'skip' | Stop;

/** The three readings of one function. */
export interface Rules {
  /** A value written in the argument list (also the result of a nested call). */
  direct(value: OperandValue, context: FunctionContext): Reading;
  /** A value of a cell that a reference argument names. */
  reference(value: OperandValue, context: FunctionContext): Reading;
  /** An item of an array constant, or an empty result in the argument list. */
  array(value: OperandValue, context: FunctionContext): Reading;
}

/** A number counts; an error stops; every other value is skipped. */
export function numberOnly(value: OperandValue): Reading {
  if (value.kind === 'number') return value.value;
  return value.kind === 'error' ? value : 'skip';
}

/** A value of the list as a number: an error or an unsupported value stops. */
export const listNumber = (value: OperandValue, context: FunctionContext): Reading =>
  numberArg(value, context.counter);

/** A one-value argument of the function `name` as a number. */
export function oneNumber(
  value: FunctionArg,
  context: FunctionContext,
  name: string
): number | Stop {
  if (value === null) return notCalculated(name);
  return numberArg(value as OperandValue | Unsupported, context.counter);
}

/** Each value of one argument by `rules`, in order, or the value that stops the call. */
export function scanValues(
  arg: FunctionArg,
  context: FunctionContext,
  rules: Rules,
  visit: (n: number) => void
): Stop | undefined {
  if (arg === null) return undefined;
  if (arg.kind === 'unsupported') return arg;
  if (arg.kind === 'reference' || arg.kind === 'array') {
    const rule = arg.kind === 'reference' ? rules.reference : rules.array;
    let stop: Stop | undefined;
    const bad = context.values(arg, (value) => {
      const r = rule(value, context);
      if (typeof r === 'object') {
        stop = r;
        return false;
      }
      if (r !== 'skip') visit(r);
      return true;
    });
    return bad ?? stop;
  }
  // An empty result of a nested call still denotes an empty cell (`functions/table.ts`).
  const r = arg.kind === 'empty' ? rules.array(arg, context) : rules.direct(arg, context);
  if (typeof r === 'object') return r;
  if (r !== 'skip') visit(r);
  return undefined;
}

/** What a function of one list keeps while it takes the numbers, and its value from them. */
export interface Tally {
  /** Take one number. Its work counts before it is done. */
  add(n: number): void;
  value(): StackValue;
}

/** A function of one or more arguments that takes the numbers of all of them, in order. */
export function overList(rules: Rules, begin: (counter: RunCounter) => Tally): FunctionEntry {
  return inOrder(1, Number.POSITIVE_INFINITY, MANY, (context) => {
    const tally = begin(context.counter);
    const visit = (n: number) => tally.add(n);
    return {
      take: (value) => scanValues(value, context, rules, visit),
      value: () => tally.value(),
    };
  });
}

/** The numbers that a call keeps, in the order of its scans. */
export class Sample {
  private readonly list: number[] = [];

  constructor(readonly counter: RunCounter) {}

  /** Keep `n`: one step of working storage before the push. */
  add(n: number): void {
    this.counter.step(1);
    this.list.push(n);
  }

  get size(): number {
    return this.list.length;
  }

  /** The numbers for one more pass: one step for each number, before the pass. */
  pass(): readonly number[] {
    this.counter.step(this.list.length);
    return this.list;
  }

  /** The numbers in ascending order: a copy, then at most `n * ceil(log2 n)` comparisons. */
  sorted(): Float64Array {
    const n = this.list.length;
    this.counter.step(n + (n < 2 ? 0 : lightSteps(n * Math.ceil(Math.log2(n)))));
    const out = Float64Array.from(this.list);
    out.sort();
    return out;
  }
}

/** One call of a function of fixed arguments: each argument by its index, then the value. */
export interface Steps {
  take(index: number, value: FunctionArg): Stop | undefined;
  value(): StackValue;
}

/** An entry whose arguments go in order (`inOrder`), with their index. */
export function fixed(
  min: number,
  max: number,
  kind: (index: number) => ArgumentKind,
  begin: (context: FunctionContext) => Steps,
  empty?: number
): FunctionEntry {
  const entry = inOrder(min, max, kind, (context) => {
    const steps = begin(context);
    let index = 0;
    return { take: (value) => steps.take(index++, value), value: () => steps.value() };
  });
  return empty === undefined ? entry : { ...entry, empty };
}

/** The rows and columns of a set. */
interface Size {
  readonly rows: number;
  readonly cols: number;
}

/** The values of one argument by position: rows and columns, and the kept positions in order. */
export interface Grid extends Size {
  /** The 0-based position of each kept value, row by row, in increasing order. */
  readonly at: readonly number[];
  /** The number at each kept position, or null for a value that the reading skips. */
  readonly value: readonly (number | null)[];
}

/** How a grid reads a value: inside a reference or an array, and written in the list. */
export interface GridRule {
  direct(value: OperandValue, context: FunctionContext): Reading;
  inside(value: OperandValue, context: FunctionContext): Reading;
}

/**
 * Each value of one set with its position: a reference of one area, an array, or one value as a
 * 1x1 set. A position that holds no cell gives no visit, and a value that the reading skips
 * gives null. The size, or the value that stops the call.
 */
export function scanGrid(
  arg: FunctionArg,
  context: FunctionContext,
  rule: GridRule,
  name: string,
  visit: (position: number, n: number | null, size: Size) => void
): Size | Stop {
  if (arg === null) return notCalculated(name);
  if (arg.kind === 'unsupported') return arg;
  if (arg.kind !== 'reference' && arg.kind !== 'array') {
    const size = { rows: 1, cols: 1 };
    const r = arg.kind === 'empty' ? 'skip' : rule.direct(arg, context);
    if (typeof r === 'object') return r;
    visit(0, r === 'skip' ? null : r, size);
    return size;
  }
  const shape = shapeOf(arg, name);
  if ('kind' in shape) return shape;
  let last = -1;
  let stop: Stop | undefined;
  const bad = context.values(arg, (v, row, col) => {
    const position = (row - shape.top) * shape.cols + (col - shape.left);
    const r = position > last ? rule.inside(v, context) : notCalculated(name);
    last = position;
    if (typeof r === 'object') stop = r;
    else visit(position, r === 'skip' ? null : r, shape);
    return stop === undefined;
  });
  return bad ?? stop ?? shape;
}

/** The grid of one argument. Each kept entry is one step before the push. */
export function readGrid(
  arg: FunctionArg,
  context: FunctionContext,
  rule: GridRule,
  name: string
): Grid | Stop {
  const at: number[] = [];
  const value: (number | null)[] = [];
  const size = scanGrid(arg, context, rule, name, (position, n) => {
    context.counter.step();
    at.push(position);
    value.push(n);
  });
  return 'kind' in size ? size : { rows: size.rows, cols: size.cols, at, value };
}

/** The pairs of numbers of two grids of the same positions. */
export interface Pairs {
  readonly xs: readonly number[];
  readonly ys: readonly number[];
}

/**
 * The numbers of a grid paired by position with those of a second argument, in one walk of both.
 * A position where both sets skip, or hold no cell, drops out. Two sets of another size are not
 * calculated: the subclauses leave "a different number of data points" unspecified. A position
 * where one set holds a number and the other skips is not calculated either: no subclause says
 * how an ignored value pairs. An error in the second set still stops the call with that error.
 * One step for each entry of the second set, and for each entry of the first that has no partner.
 */
export function pairWith(
  first: Grid,
  arg: FunctionArg,
  context: FunctionContext,
  rule: GridRule,
  name: string
): Pairs | Stop {
  const xs: number[] = [];
  const ys: number[] = [];
  let i = 0;
  let refused = false;
  const skipTo = (position: number) => {
    while (!refused && i < first.at.length && first.at[i]! < position) {
      context.counter.step();
      refused = first.value[i] !== null;
      i += 1;
    }
  };
  const size = scanGrid(arg, context, rule, name, (position, n, { rows, cols }) => {
    if (rows !== first.rows || cols !== first.cols) refused = true;
    skipTo(position);
    if (refused) return;
    context.counter.step();
    const partner = first.at[i] === position ? first.value[i++]! : null;
    if ((partner === null) !== (n === null)) refused = true;
    else if (partner !== null) {
      xs.push(partner);
      ys.push(n!);
    }
  });
  if ('kind' in size) return size;
  if (size.rows !== first.rows || size.cols !== first.cols) return notCalculated(name);
  skipTo(Number.POSITIVE_INFINITY);
  return refused ? notCalculated(name) : { xs, ys };
}

/** The exact mean of the numbers, rounded once, so no common offset loses a digit. */
export function meanOf(values: Float64Array): number {
  const moments = new Moments();
  for (const value of values) moments.add(value, false);
  return moments.mean();
}
