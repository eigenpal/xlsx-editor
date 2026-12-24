/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// SEQUENCE(rows, columns, start, step): a grid of `rows` by `columns` numbers, row by row, from
// `start` by `step` (an extension of the register; ECMA-376 does not define it).
//
// - SEQUENCE gives one row when a caller omits the row count but supplies columns.
//   Optional columns, start and step default to one. Compute each value from its index,
//   so a fractional step cannot accumulate error. Refuse a size or an integer beyond the
//   supported range. The connected writer tests check a fractional start and step.
// - MUNIT makes an identity matrix for array arguments such as those of MMULT
//   (ECMA-376 Part 1, 18.17.7.217). The extension itself has no standard subclause.
// - The grid counts one step for each item before it is made (`grid.ts`), so the step cap of
//   the run bounds it. The call reads no cell.
import { errorValue, numberResult } from '../../../formula/formula-values';
import {
  numberArg,
  type FunctionArg,
  type FunctionContext,
  type FunctionEntry,
} from '../../functions/table';
import type { StackValue } from '../../evaluate';
import { arrayEntry, arrayOf, integerArg, newBlock, notCalculated, one } from './grid';

const NAME = 'SEQUENCE';

/** A number argument, 1 when absent, or the value that stops the call. */
function numberOr1(arg: FunctionArg | undefined, context: FunctionContext) {
  return arg == null ? 1 : numberArg(one(arg), context.counter);
}

function sequence(args: readonly FunctionArg[], context: FunctionContext): StackValue {
  const rows = args[0] == null ? 1 : integerArg(NAME, args[0], context);
  if (typeof rows !== 'number') return rows;
  const cols = args[1] == null ? 1 : integerArg(NAME, args[1], context);
  if (typeof cols !== 'number') return cols;
  const start = numberOr1(args[2], context);
  if (typeof start !== 'number') return start;
  const step = numberOr1(args[3], context);
  if (typeof step !== 'number') return step;
  if (rows < 1 || cols < 1) return notCalculated(NAME);
  const span = (rows * cols - 1) * step;
  if (![start, step, span, start + span].every((n) => Math.abs(n) <= Number.MAX_SAFE_INTEGER))
    return notCalculated(NAME);
  const out = newBlock(rows, cols, context);
  for (let i = 0; i < out.items.length; i++) out.items[i] = numberResult(start + i * step);
  return arrayOf(out);
}

export const SEQUENCE: FunctionEntry = arrayEntry(NAME, 1, 4, () => 'one', sequence, [], 0);

export const MUNIT: FunctionEntry = arrayEntry(
  'MUNIT',
  1,
  1,
  () => 'one',
  (args, context) => {
    const n = integerArg('MUNIT', args[0], context);
    if (typeof n !== 'number') return n;
    if (n < 1) return errorValue('#VALUE!');
    const out = newBlock(n, n, context);
    const unit = numberResult(1);
    for (let i = 0; i < out.items.length; i += n + 1) out.items[i] = unit;
    return arrayOf(out);
  }
);
