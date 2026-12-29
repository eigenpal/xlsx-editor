/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// TOCOL, TOROW, WRAPROWS and WRAPCOLS: a grid as one line, and one line as a grid (extensions
// of the register; ECMA-376 defines none of them).
//
// - TOCOL(array, ignore, scan_by_column) gives the values of the grid as one column, and TOROW
//   as one row: row by row, or column by column when `scan_by_column` is TRUE (a logical value
//   by design D3; FALSE when absent). `ignore` is 0 (keep every value, the default), 1 (leave out
//   the positions with no value), 2 (leave out the errors) or 3 (both); another value has no
//   measured result: not calculated. A result with no value left has no value of 18.17.3: not
//   calculated.
// - WRAPROWS(vector, wrap_count, pad_with) puts one row or one column of values into rows of
//   `wrap_count` values, and WRAPCOLS into columns of `wrap_count` values, in order. A grid of
//   several rows and columns or a count below one is refused. The count cannot extend
//   a single row or column beyond the vector. A short line takes the pad value or #N/A.
// - A position with no value is the number 0 where it is kept (`grid.ts`). The grid reads once.
//   The read and the result each count one step for each item before they are made.
import {
  errorValue,
  toLogical,
  type CalculatedValue,
  type OperandValue,
} from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import type { FunctionArg, FunctionContext, FunctionEntry } from '../../functions/table';
import {
  arrayEntry,
  arrayOf,
  blockOf,
  gridOf,
  integerArg,
  newBlock,
  notCalculated,
  one,
} from './grid';

/** TOCOL (`column`) or TOROW: the kept values of the grid, in scan order. */
function line(
  name: string,
  column: boolean,
  args: readonly FunctionArg[],
  context: FunctionContext
): StackValue {
  const grid = gridOf(args[0], name);
  if (grid.kind === 'error' || grid.kind === 'unsupported') return grid;
  let ignore = 0;
  if (args[1] != null) {
    const n = integerArg(name, args[1], context);
    if (typeof n !== 'number') return n;
    if (n < 0 || n > 3) return notCalculated(name);
    ignore = n;
  }
  let byColumn = false;
  if (args[2] != null) {
    const flag = toLogical(one(args[2]) as OperandValue);
    if (typeof flag !== 'boolean') return flag;
    byColumn = flag;
  }
  const block = blockOf(grid, 0, 0, grid.rows, grid.cols, context);
  if ('kind' in block) return block;
  const kept: CalculatedValue[] = [];
  const total = block.rows * block.cols;
  for (let i = 0; i < total; i += 1) {
    const at = byColumn ? (i % block.rows) * block.cols + Math.floor(i / block.rows) : i;
    if (ignore & 1 && block.blank[at]) continue;
    const value = block.items[at]!;
    if (ignore & 2 && !block.blank[at] && value.kind === 'error') continue;
    kept.push(value);
  }
  if (kept.length === 0) return notCalculated(name);
  const out = column ? newBlock(kept.length, 1, context) : newBlock(1, kept.length, context);
  for (let i = 0; i < kept.length; i += 1) out.items[i] = kept[i]!;
  return arrayOf(out);
}

/** WRAPROWS (`rows`) or WRAPCOLS: the values of one line in lines of `wrap_count`. */
function wrap(
  name: string,
  rows: boolean,
  args: readonly FunctionArg[],
  context: FunctionContext
): StackValue {
  const grid = gridOf(args[0], name);
  if (grid.kind === 'error' || grid.kind === 'unsupported') return grid;
  if (grid.rows > 1 && grid.cols > 1) return notCalculated(name);
  const size = integerArg(name, args[1], context);
  if (typeof size !== 'number') return size;
  const n = grid.rows * grid.cols;
  if (size < 1) return notCalculated(name);
  const count = Math.min(size, n);
  const lines = Math.ceil(n / count);
  let pad: CalculatedValue | undefined;
  if (lines * count > n) {
    const value = args[2] == null ? errorValue('#N/A') : one(args[2]);
    if (value.kind === 'empty' || value.kind === 'unsupported') return notCalculated(name);
    pad = value;
  }
  const vector = blockOf(grid, 0, 0, grid.rows, grid.cols, context);
  if ('kind' in vector) return vector;
  const out = rows ? newBlock(lines, count, context) : newBlock(count, lines, context);
  for (let i = 0; i < lines * count; i += 1) {
    const value = i < n ? vector.items[i]! : pad!;
    const major = Math.floor(i / count);
    const minor = i % count;
    out.items[rows ? major * count + minor : minor * lines + major] = value;
  }
  return arrayOf(out);
}

const GRID_THEN_ONE = (index: number) => (index === 0 ? 'many' : 'one') as 'many' | 'one';

export const TOCOL: FunctionEntry = arrayEntry(
  'TOCOL',
  1,
  3,
  GRID_THEN_ONE,
  (args, context) => line('TOCOL', true, args, context),
  [],
  1
);

export const TOROW: FunctionEntry = arrayEntry(
  'TOROW',
  1,
  3,
  GRID_THEN_ONE,
  (args, context) => line('TOROW', false, args, context),
  [],
  1
);

export const WRAPROWS: FunctionEntry = arrayEntry(
  'WRAPROWS',
  2,
  3,
  GRID_THEN_ONE,
  (args, context) => wrap('WRAPROWS', true, args, context),
  [2],
  2
);

export const WRAPCOLS: FunctionEntry = arrayEntry(
  'WRAPCOLS',
  2,
  3,
  GRID_THEN_ONE,
  (args, context) => wrap('WRAPCOLS', false, args, context),
  [2],
  2
);
