/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// CHOOSECOLS, CHOOSEROWS, TAKE and DROP: a part of a grid, by positions (extensions of the
// register; ECMA-376 defines none of them).
//
// - CHOOSECOLS(array, n1, n2, ...) and CHOOSEROWS give the columns or rows at the 1-based
//   positions n1, n2, ..., in that order, repeats included. A negative position counts from the
//   end: -1 is the last one. A position of 0 or past the grid has no measured result: not
//   calculated. Each position takes one value: an array of positions in an argument of one
//   value is `array-operation` (design D4).
// - TAKE(array, rows, columns) keeps the first `rows` rows, or the last ones for a negative
//   count, and the same for columns; DROP(array, rows, columns) leaves them out. A count past the
//   grid takes the whole grid. Columns are all columns when absent. A result with no rows or no
//   columns (a count of 0, or a DROP of every row or column) has no value of 18.17.3: not
//   calculated. Omitted row and column counts keep the corresponding axis.
// - A reference reads only the cells that the result holds: each chosen column or row, or the
//   one area that TAKE or DROP keeps. The result counts one step for each item before it is made
//   (`grid.ts`).
import type { StackValue, ArrayValue } from '../../evaluate';
import type { FunctionArg, FunctionContext, FunctionEntry } from '../../functions/table';
import {
  arrayEntry,
  arrayOf,
  blockOf,
  gridOf,
  integerArg,
  newBlock,
  notCalculated,
  readArea,
  type Grid,
} from './grid';

/** The most positions of one CHOOSECOLS or CHOOSEROWS call. */
export const MAX_CHOSEN = 254;

/** A 1-based position, negative from the end, as a 0-based index, or undefined when outside. */
function indexOf(position: number, length: number): number | undefined {
  if (position >= 1 && position <= length) return position - 1;
  if (position <= -1 && position >= -length) return length + position;
  return undefined;
}

/** The chosen columns (or rows when `rows`) of a grid, in the order of the positions. */
function choose(
  name: string,
  rows: boolean,
  args: readonly FunctionArg[],
  context: FunctionContext
): StackValue {
  const grid = gridOf(args[0], name);
  if (grid.kind === 'error' || grid.kind === 'unsupported') return grid;
  const g: Grid = grid;
  const length = rows ? g.rows : g.cols;
  const chosen: number[] = [];
  for (let i = 1; i < args.length; i += 1) {
    const position = integerArg(name, args[i], context);
    if (typeof position !== 'number') return position;
    const at = indexOf(position, length);
    if (at === undefined) return notCalculated(name);
    chosen.push(at);
  }
  const out = rows
    ? newBlock(chosen.length, g.cols, context)
    : newBlock(g.rows, chosen.length, context);
  for (let k = 0; k < chosen.length; k += 1) {
    const at = chosen[k]!;
    const input = rows
      ? readArea(g, at, 0, 1, g.cols, context, (_r, c, value) => {
          out.items[k * g.cols + c] = value;
        })
      : readArea(g, 0, at, g.rows, 1, context, (r, _c, value) => {
          out.items[r * chosen.length + k] = value;
        });
    if (input) return input;
  }
  return arrayOf(out);
}

/** The first and the count of positions that TAKE keeps, or undefined for none. */
function taken(count: number, length: number): [number, number] | undefined {
  if (count === 0) return undefined;
  const n = Math.min(Math.abs(count), length);
  return count > 0 ? [0, n] : [length - n, n];
}

/** The first and the count of positions that DROP keeps, or undefined for none. */
function dropped(count: number, length: number): [number, number] | undefined {
  const n = Math.min(Math.abs(count), length);
  if (n === length) return undefined;
  return count >= 0 ? [n, length - n] : [0, length - n];
}

/** TAKE or DROP: one area of the grid, by the counts of rows and columns. */
function part(
  name: string,
  keep: (count: number, length: number) => [number, number] | undefined,
  args: readonly FunctionArg[],
  context: FunctionContext
): StackValue {
  const grid = gridOf(args[0], name);
  if (grid.kind === 'error' || grid.kind === 'unsupported') return grid;
  const g: Grid = grid;
  let rowRange: [number, number] | undefined = [0, g.rows];
  if (args[1] != null) {
    const rowCount = integerArg(name, args[1], context);
    if (typeof rowCount !== 'number') return rowCount;
    rowRange = keep(rowCount, g.rows);
  } else if (args[2] == null) return notCalculated(name);
  let colRange: [number, number] | undefined = [0, g.cols];
  if (args[2] != null) {
    const colCount = integerArg(name, args[2], context);
    if (typeof colCount !== 'number') return colCount;
    colRange = keep(colCount, g.cols);
  }
  if (!rowRange || !colRange) return notCalculated(name);
  const block = blockOf(g, rowRange[0], colRange[0], rowRange[1], colRange[1], context);
  return 'kind' in block ? block : (arrayOf(block) satisfies ArrayValue);
}

const GRID_THEN_ONE = (index: number) => (index === 0 ? 'many' : 'one') as 'many' | 'one';

export const CHOOSECOLS: FunctionEntry = arrayEntry(
  'CHOOSECOLS',
  2,
  MAX_CHOSEN + 1,
  GRID_THEN_ONE,
  (args, context) => choose('CHOOSECOLS', false, args, context)
);

export const CHOOSEROWS: FunctionEntry = arrayEntry(
  'CHOOSEROWS',
  2,
  MAX_CHOSEN + 1,
  GRID_THEN_ONE,
  (args, context) => choose('CHOOSEROWS', true, args, context)
);

export const TAKE: FunctionEntry = arrayEntry(
  'TAKE',
  2,
  3,
  GRID_THEN_ONE,
  (args, context) => part('TAKE', taken, args, context),
  [],
  1
);

export const DROP: FunctionEntry = arrayEntry(
  'DROP',
  2,
  3,
  GRID_THEN_ONE,
  (args, context) => part('DROP', dropped, args, context),
  [],
  1
);
