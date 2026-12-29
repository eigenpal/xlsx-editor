/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The shared reads of the rearrange family: the grid of an argument, a block of it read sparse,
// the integer arguments, and an entry that gives its array only where several values are
// expected.
//
// - ECMA-376 defines none of these functions: each name is an extension of the register
//   (`function-register.md`). Each entry calculates only the forms whose result follows from the
//   positions alone, and every other form is `function-not-calculated` with the name, never a
//   guessed value or error.
// - A grid is a reference of one area, an array, or one value as a 1x1 array (design D4:
//   "A single value in a parameter that takes several values is a 1x1 array", 18.17.2.4). A
//   reference of several areas is not calculated.
// - Array results only where several values are expected. Where one value is expected, such as
//   the value of a cell or an argument of one value, the call is not calculated and reads no
//   argument. A single-cell formula never takes the first value of an array (18.17.2.7), and no
//   entry places a spill.
// - A block counts one step for each item before it allocates or reads anything, so the step
//   cap of the run (design D6) bounds every array. A reference block reads only its own area,
//   sparse, through `context.values`, which records the read for a connected run.
// - A cell with no value is the number 0 of the new array, as the TRANSPOSE family reads it: an
//   array holds no empty item. The block keeps which positions had no value, for the modes that
//   skip them.
// - An integer argument converts by design D3 and takes its integer part, as the first set reads
//   a position or a count (design D5). A number whose two readings have different integer parts,
//   such as 0.29*100, is not calculated, with the name of the function (`integer-part.ts`).
import type { CalculatedValue, Stop } from '../../../formula/formula-values';
import type { ArrayValue, Reference, StackValue } from '../../evaluate';
import {
  eager,
  type ArgumentKind,
  type FunctionArg,
  type FunctionCall,
  type FunctionContext,
  type FunctionEntry,
} from '../../functions/table';
import { integerArg as integerOf, notCalculated, one, stopOf } from '../references/values';

export { notCalculated, one, stopOf };

export const ZERO: CalculatedValue = Object.freeze({ kind: 'number', value: 0 });

/**
 * The integer part of a number argument of `name` (design D3 and D5), or the value that stops.
 * `name` is the registered name, which a refused argument reports.
 */
export const integerArg = (
  name: string,
  value: FunctionArg | undefined,
  context: FunctionContext
): number | Stop => integerOf(name, one(value), context.counter);

/** The grid of an argument: its size, and the value it reads from. */
export type Grid =
  | {
      readonly kind: 'reference';
      readonly ref: Reference;
      readonly rows: number;
      readonly cols: number;
    }
  | {
      readonly kind: 'array';
      readonly array: ArrayValue;
      readonly rows: number;
      readonly cols: number;
      /** One empty value as a 1x1 grid: its one position has no value. */
      readonly empty?: true;
    };

/**
 * The grid of an argument, or the value that stops the call: an error or an unsupported value
 * as the argument itself stops it (design D3), and a reference of several areas is not
 * calculated.
 */
export function gridOf(arg: FunctionArg | undefined, name: string): Grid | Stop {
  if (arg === null || arg === undefined) return notCalculated(name);
  if (arg.kind === 'unsupported' || arg.kind === 'error') return arg;
  if (arg.kind === 'reference') {
    if (arg.areas.length !== 1) return notCalculated(name);
    const a = arg.areas[0]!;
    return { kind: 'reference', ref: arg, rows: a.bottom - a.top + 1, cols: a.right - a.left + 1 };
  }
  if (arg.kind === 'array') return { kind: 'array', array: arg, rows: arg.rows, cols: arg.cols };
  // One value. An empty one, as of IFERROR inside a list, is an empty cell.
  if (arg.kind === 'empty')
    return {
      kind: 'array',
      array: { kind: 'array', rows: 1, cols: 1, items: [ZERO] },
      rows: 1,
      cols: 1,
      empty: true,
    };
  return {
    kind: 'array',
    array: { kind: 'array', rows: 1, cols: 1, items: [arg] },
    rows: 1,
    cols: 1,
  };
}

/** The items of a block, row by row, and the positions that had no value. */
export interface Block {
  readonly rows: number;
  readonly cols: number;
  readonly items: CalculatedValue[];
  /** 1 at each position with no value: a missing or empty cell. */
  readonly blank: Uint8Array;
}

/**
 * A new block of `rows` by `cols` positions with no value. It counts one step for each position
 * before it allocates, so the step cap bounds it (design D6).
 */
export function newBlock(rows: number, cols: number, context: FunctionContext): Block {
  const count = rows * cols;
  context.counter.step(count);
  return {
    rows,
    cols,
    items: new Array<CalculatedValue>(count).fill(ZERO),
    blank: new Uint8Array(count).fill(1),
  };
}

/** A visit of one value of an area, at its 0-based row and column inside the area. */
export type Put = (row: number, col: number, value: CalculatedValue) => void;

/**
 * Visit each value of the area of a grid at 0-based `top` and `left`, `rows` by `cols`, inside
 * the grid: each item of an array, one step each, or each existing cell of a reference with a
 * value, through `context.values`, which counts its steps and records the read. A position with
 * no value is not visited. An unsupported input stops the read and is returned.
 */
export function readArea(
  grid: Grid,
  top: number,
  left: number,
  rows: number,
  cols: number,
  context: FunctionContext,
  put: Put
): Stop | undefined {
  if (grid.kind === 'array') {
    if (grid.empty) return undefined;
    const items = grid.array.items;
    for (let r = 0; r < rows; r += 1)
      for (let c = 0; c < cols; c += 1) {
        context.counter.step();
        put(r, c, items[(top + r) * grid.cols + left + c]!);
      }
    return undefined;
  }
  const a = grid.ref.areas[0]!;
  const area = {
    top: a.top + top,
    left: a.left + left,
    bottom: a.top + top + rows - 1,
    right: a.left + left + cols - 1,
    ...(a.prefix ? { prefix: a.prefix } : {}),
  };
  const ref: Reference = { kind: 'reference', sheet: grid.ref.sheet, areas: [area] };
  return context.values(ref, (value, row, col) => {
    if (value.kind !== 'empty') put(row - area.top, col - area.left, value);
  });
}

/** The block of the area of a grid (`readArea`), in a new block (`newBlock`). */
export function blockOf(
  grid: Grid,
  top: number,
  left: number,
  rows: number,
  cols: number,
  context: FunctionContext
): Block | Stop {
  const block = newBlock(rows, cols, context);
  const input = readArea(grid, top, left, rows, cols, context, (r, c, value) => {
    block.items[r * cols + c] = value;
    block.blank[r * cols + c] = 0;
  });
  return input ?? block;
}

/** The array of a block. */
export const arrayOf = (block: Pick<Block, 'rows' | 'cols' | 'items'>): ArrayValue => ({
  kind: 'array',
  rows: block.rows,
  cols: block.cols,
  items: block.items,
});

/** A call that has its value now and reads no argument. */
const settled = (value: StackValue): FunctionCall => ({
  next: () => undefined,
  take: () => undefined,
  value: () => value,
});

/**
 * An entry that gives an array: it evaluates each argument, in order, then computes its value
 * (`eager`), only in an argument that takes several values. Elsewhere it is not calculated and
 * reads no argument. A caller can allow omitted arguments from a given index.
 *
 * Arguments stop the call as an operator's operands do (design D3): an unsupported argument
 * first, then the leftmost error. A pad value at an index of `pads` is a value to place, not an
 * operand: an error there does not stop the call, and the function decides its use.
 */
export function arrayEntry(
  name: string,
  min: number,
  max: number,
  kind: (index: number) => ArgumentKind,
  compute: (args: readonly FunctionArg[], context: FunctionContext) => StackValue,
  pads: readonly number[] = [],
  empty?: number
): FunctionEntry {
  const base = eager(min, max, kind, (args, context) => {
    const operands = args.map((arg, index) =>
      pads.includes(index) && arg?.kind === 'error' ? null : arg
    );
    const stop = stopOf(operands);
    return stop ?? compute(args, context);
  });
  return {
    min,
    max,
    kind,
    ...(empty === undefined ? {} : { empty }),
    start: (count, context) =>
      context.kind === 'many' ? base.start(count, context) : settled(notCalculated(name)),
  };
}
