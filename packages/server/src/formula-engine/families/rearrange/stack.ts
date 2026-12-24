/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// HSTACK, VSTACK and EXPAND: a larger grid from one or more grids (extensions of the register;
// ECMA-376 defines none of them).
//
// - HSTACK(array1, array2, ...) puts the grids side by side, left to right; VSTACK puts them one
//   under the other, top to bottom. Grids of different heights (HSTACK) or widths (VSTACK)
//   leave positions beyond the shorter grid. Those positions hold #N/A. A missing cell
//   inside a source grid keeps the normal value zero.
// - EXPAND keeps each omitted dimension and appends a caller's pad value or #N/A.
//   An explicit pad error affects the added positions only. A smaller size remains unsupported.
// - Each grid reads once, into its place of the result. The result counts one step for each
//   item before it is made (`grid.ts`).
import { errorValue, type CalculatedValue } from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import type { FunctionArg, FunctionContext, FunctionEntry } from '../../functions/table';
import {
  arrayEntry,
  arrayOf,
  gridOf,
  integerArg,
  newBlock,
  notCalculated,
  one,
  readArea,
  type Grid,
} from './grid';

/** The most grids of one HSTACK or VSTACK call. */
export const MAX_STACKED = 254;

/** HSTACK (`across`) or VSTACK: the grids in order, padded at the right or bottom. */
function stack(
  name: string,
  across: boolean,
  args: readonly FunctionArg[],
  context: FunctionContext
): StackValue {
  const grids: Grid[] = [];
  for (const arg of args) {
    const grid = gridOf(arg, name);
    if (grid.kind === 'error' || grid.kind === 'unsupported') return grid;
    grids.push(grid);
  }
  let side = 0;
  let length = 0;
  for (const g of grids) {
    side = Math.max(side, across ? g.rows : g.cols);
    length += across ? g.cols : g.rows;
  }
  const rows = across ? side : length;
  const cols = across ? length : side;
  const out = newBlock(rows, cols, context);
  const missing = errorValue('#N/A');
  let offset = 0;
  for (const g of grids) {
    const top = across ? 0 : offset;
    const left = across ? offset : 0;
    if (across) {
      for (let row = g.rows; row < rows; row++)
        out.items.fill(missing, row * cols + left, row * cols + left + g.cols);
    } else if (g.cols < cols) {
      for (let row = top; row < top + g.rows; row++)
        out.items.fill(missing, row * cols + g.cols, (row + 1) * cols);
    }
    const input = readArea(g, 0, 0, g.rows, g.cols, context, (r, c, value) => {
      out.items[(top + r) * cols + left + c] = value;
    });
    if (input) return input;
    offset += across ? g.cols : g.rows;
  }
  return arrayOf(out);
}

/** EXPAND: the grid at the top left of a larger grid, padded with `pad_with`. */
function expand(args: readonly FunctionArg[], context: FunctionContext): StackValue {
  const grid = gridOf(args[0], 'EXPAND');
  if (grid.kind === 'error' || grid.kind === 'unsupported') return grid;
  if (args[1] == null && args[2] == null) return notCalculated('EXPAND');
  const rows = args[1] == null ? grid.rows : integerArg('EXPAND', args[1], context);
  if (typeof rows !== 'number') return rows;
  let cols = grid.cols;
  if (args[2] != null) {
    const n = integerArg('EXPAND', args[2], context);
    if (typeof n !== 'number') return n;
    cols = n;
  }
  if (rows < grid.rows || cols < grid.cols) return notCalculated('EXPAND');
  let pad: CalculatedValue | undefined;
  if (rows * cols > grid.rows * grid.cols) {
    const value = args[3] == null ? errorValue('#N/A') : one(args[3]);
    if (value.kind === 'empty' || value.kind === 'unsupported') return notCalculated('EXPAND');
    pad = value;
  }
  const out = newBlock(rows, cols, context);
  // The added positions take the pad; a position of the grid with no value stays the number 0.
  if (pad)
    for (let r = 0; r < rows; r += 1)
      for (let c = r < grid.rows ? grid.cols : 0; c < cols; c += 1) out.items[r * cols + c] = pad;
  const input = readArea(grid, 0, 0, grid.rows, grid.cols, context, (r, c, value) => {
    out.items[r * cols + c] = value;
  });
  return input ?? arrayOf(out);
}

const MANY_ARGS = () => 'many' as const;

export const HSTACK: FunctionEntry = arrayEntry(
  'HSTACK',
  1,
  MAX_STACKED,
  MANY_ARGS,
  (args, context) => stack('HSTACK', true, args, context)
);

export const VSTACK: FunctionEntry = arrayEntry(
  'VSTACK',
  1,
  MAX_STACKED,
  MANY_ARGS,
  (args, context) => stack('VSTACK', false, args, context)
);

export const EXPAND: FunctionEntry = arrayEntry(
  'EXPAND',
  2,
  4,
  (index) => (index === 0 ? 'many' : 'one'),
  expand,
  [3],
  1
);
