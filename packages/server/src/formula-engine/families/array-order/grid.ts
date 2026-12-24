/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The shared reads of the array order family: an argument as a grid of values, an option as one
// value, and a grid of lines as a new array. Every read counts its steps before its work.
//
// - An array is a value of type array (ECMA-376 Part 1, 18.17.2.6): its elements can have any
//   type. A reference of one area, an array, or one value is a grid. 18.17.2.4 treats one value
//   passed where several are expected as a 1x1 array. A reference of several areas has no stated
//   result here: `function-not-calculated` with the name.
// - A cell with no value is `null` in the grid. An array holds no empty item, so a new array
//   gives it the number 0, as a value result of design D3 gives an empty cell. A function that
//   must compare such a cell refuses it instead: its place in an order is not stated.
// - Work and storage: a grid of a reference counts one step for each position before it
//   allocates or reads anything, so the step cap of the run (design D6) bounds the allocation.
import {
  toLogical,
  unsupported,
  type CalculatedValue,
  type OperandValue,
  type Stop,
} from '../../../formula/formula-values';
import type { ArrayValue, StackValue } from '../../evaluate';
import {
  inOrder,
  type ArgumentKind,
  type Fold,
  type FunctionArg,
  type FunctionCall,
  type FunctionContext,
  type FunctionEntry,
} from '../../functions/table';

export const ZERO: CalculatedValue = Object.freeze({ kind: 'number', value: 0 });

/** The values of a grid, row by row. `null` is a cell with no value. */
export interface Grid {
  readonly rows: number;
  readonly cols: number;
  readonly items: readonly (CalculatedValue | null)[];
}

/** The value of a form that the family does not calculate, with the function name. */
export const notCalculated = (name: string) => unsupported('function-not-calculated', name);

/** A call that has its value now and reads no argument. */
export const settled = (value: StackValue): FunctionCall => ({
  next: () => undefined,
  take: () => undefined,
  value: () => value,
});

/**
 * The grid of `arg`. An error or an unsupported value as the argument itself stops the call
 * (design D3). A reference reads its existing cells only, through `context.values`, which records
 * each read for a connected run, and stops at its first unsupported input.
 */
export function readGrid(
  arg: FunctionArg,
  context: Pick<FunctionContext, 'counter' | 'values'>,
  name: string
): Grid | Stop {
  if (arg === null) return notCalculated(name);
  if (arg.kind === 'unsupported' || arg.kind === 'error') return arg;
  if (arg.kind === 'reference') {
    if (arg.areas.length !== 1) return notCalculated(name);
    const a = arg.areas[0]!;
    const rows = a.bottom - a.top + 1;
    const cols = a.right - a.left + 1;
    // A reference area is at most 2^34 cells, so the product is an exact integer.
    context.counter.step(rows * cols);
    const items = new Array<CalculatedValue | null>(rows * cols).fill(null);
    const input = context.values(arg, (value, row, col) => {
      items[(row - a.top) * cols + (col - a.left)] = value.kind === 'empty' ? null : value;
    });
    if (input) return input;
    return { rows, cols, items };
  }
  if (arg.kind === 'array') {
    context.counter.step(arg.rows * arg.cols);
    return { rows: arg.rows, cols: arg.cols, items: arg.items };
  }
  context.counter.step();
  return { rows: 1, cols: 1, items: [arg.kind === 'empty' ? null : arg] };
}

/**
 * One option value, or `undefined` for an omitted argument. A grid of one position gives its
 * value: an empty cell is an empty operand. A grid of several positions is not one option, so
 * the call is not calculated: the family never takes the first element in place of the rest.
 */
export function readOption(
  arg: FunctionArg,
  context: FunctionContext,
  name: string
): OperandValue | undefined | Stop {
  if (arg === null) return undefined;
  const grid = readGrid(arg, context, name);
  if ('kind' in grid) return grid;
  if (grid.rows !== 1 || grid.cols !== 1) return notCalculated(name);
  const value = grid.items[0]!;
  return value === null ? { kind: 'empty' } : value;
}

/** Whether a value read by the family stops the call. */
export const isStop = (v: unknown): v is Stop =>
  typeof v === 'object' &&
  v !== null &&
  'kind' in v &&
  (v.kind === 'error' || v.kind === 'unsupported');

/**
 * An option read in order: undefined when omitted, else its value as `check` reads it, or the
 * value that stops the call.
 */
export function option<T>(
  arg: FunctionArg,
  context: FunctionContext,
  name: string,
  check: (value: OperandValue) => T | Stop
): T | undefined | Stop {
  const value = readOption(arg, context, name);
  if (value === undefined) return undefined;
  if (value.kind === 'unsupported') return value;
  return check(value);
}

/** A whole number from `low` to `high` in an option, or the value that stops the call. */
export function wholeOption(
  value: OperandValue,
  low: number,
  high: number,
  name: string
): number | Stop {
  if (value.kind === 'error') return value;
  if (value.kind !== 'number' || !Number.isInteger(value.value)) return notCalculated(name);
  if (value.value < low || value.value > high) return notCalculated(name);
  return value.value;
}

/** A logical option (design D3): a number is true when it is not 0, text depends on the locale. */
export function logicalOption(value: OperandValue): boolean | Stop {
  return toLogical(value);
}

/** A sort order option: 1 ascending, -1 descending. Every other value is not calculated. */
export function orderOption(value: OperandValue, name: string): 1 | -1 | Stop {
  if (value.kind === 'error') return value;
  if (value.kind === 'number' && (value.value === 1 || value.value === -1)) return value.value;
  return notCalculated(name);
}

/** The number of lines of a grid: rows, or columns when `byCol`. */
export const lineCount = (grid: Grid, byCol: boolean) => (byCol ? grid.cols : grid.rows);

/** The length of each line of a grid. */
export const lineLength = (grid: Grid, byCol: boolean) => (byCol ? grid.rows : grid.cols);

/** The value at position `at` of line `line`. */
export function itemAt(grid: Grid, byCol: boolean, line: number, at: number) {
  return byCol ? grid.items[at * grid.cols + line]! : grid.items[line * grid.cols + at]!;
}

/**
 * A new array of the lines `order` of `grid`, in that order: rows, or columns when `byCol`. A
 * cell with no value is the number 0. Counts one step for each item before it allocates.
 */
export function linesArray(
  grid: Grid,
  byCol: boolean,
  order: readonly number[],
  context: FunctionContext
): ArrayValue {
  const length = lineLength(grid, byCol);
  context.counter.step(order.length * length);
  const rows = byCol ? length : order.length;
  const cols = byCol ? order.length : length;
  const items = new Array<CalculatedValue>(rows * cols);
  for (let k = 0; k < order.length; k += 1)
    for (let at = 0; at < length; at += 1) {
      const v = itemAt(grid, byCol, order[k]!, at) ?? ZERO;
      if (byCol) items[at * cols + k] = v;
      else items[k * cols + at] = v;
    }
  return { kind: 'array', rows, cols, items };
}

/**
 * An entry of the family: its arguments in order, as `inOrder` takes them, only where the call is
 * in an argument that takes several values. Elsewhere the array has no place: a connected run
 * places no spill and refuses an array formula, and the family never gives the first value of
 * 18.17.2.7 in place of the array. So the call is `function-not-calculated` and reads nothing.
 */
export function arrayEntry(
  name: string,
  min: number,
  max: number,
  empty: number | undefined,
  kind: (index: number) => ArgumentKind,
  begin: (context: FunctionContext) => Fold
): FunctionEntry {
  const base = inOrder(min, max, kind, begin);
  return {
    min,
    max,
    ...(empty === undefined ? {} : { empty }),
    kind,
    start(count, context) {
      if (context.kind !== 'many') return settled(notCalculated(name));
      return base.start(count, context);
    },
  };
}
