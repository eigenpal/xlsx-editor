/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The matrix family: MDETERM (ECMA-376 Part 1, 18.17.7.207), MINVERSE (18.17.7.215) and MMULT
// (18.17.7.217) as entries of the function table. TRANSPOSE (18.17.7.327) is in its own family.
//
// - MINVERSE and MMULT give an array. An argument that takes several values, such as the array
//   of INDEX, receives it whole. Where one value is expected, the call is not calculated: the
//   array has no place in one cell, and no result spreads to other cells. 18.17.2.7 also permits
//   the first item there, and LINEST, LOGEST, TREND, GROWTH and FREQUENCY use that reading.
// - Each call checks the shape first: MDETERM and MINVERSE give #VALUE! for a matrix that is not
//   square, and MMULT for columns of array-1 other than rows of array-2, as stated. Then each
//   value: an error stops the call with it; an empty cell, text or a logical value is
//   unspecified, so not calculated (`read.ts`).
// - The kernels (`kernels.ts`) charge every product and every item on the run counter. A
//   singular matrix gives MDETERM 0, as stated; MINVERSE of it is unspecified: not calculated.
//   A result past the double range is #NUM!.
// - Each input is the exact value of its double. Rows that depend on each other as decimals,
//   such as 0.1, 0.3 and 0.7, 2.1, can be independent as doubles. MDETERM then gives a value near
//   0, which 18.17.7.207 permits, and MINVERSE gives very large values.
import { errorValue, numberResult, type Stop } from '../../../formula/formula-values';
import type { ArrayValue, StackValue } from '../../evaluate';
import {
  eager,
  MANY,
  type FunctionArg,
  type FunctionContext,
  type FunctionEntry,
} from '../../functions/table';
import {
  determinant,
  inverse,
  multiply,
  type MatrixFailure,
  type MatrixOutcome,
  type Rectangle,
} from './kernels';
import { notCalculated, readMatrix, shapeOf } from './read';
import { oneResult } from './one-result';

/** The value of a kernel failure, by the standard: #VALUE!, not calculated, or #NUM!. */
function failure(name: string, reason: MatrixFailure): Stop {
  if (reason === 'shape') return errorValue('#VALUE!');
  if (reason === 'singular') return notCalculated(name);
  return errorValue('#NUM!');
}

/** One square matrix of numbers, or the value that stops the call. */
function square(arg: FunctionArg, context: FunctionContext, name: string) {
  const shape = shapeOf(arg, name);
  if ('kind' in shape) return shape;
  if (shape.rows !== shape.cols) return errorValue('#VALUE!');
  return readMatrix(arg, shape, context, name);
}

/** MDETERM: the determinant of a square matrix of numbers. */
function mdeterm(args: readonly FunctionArg[], context: FunctionContext): StackValue {
  const matrix = square(args[0]!, context, 'MDETERM');
  if ('kind' in matrix) return matrix;
  const outcome = determinant(matrix, context.counter);
  return outcome.ok ? numberResult(outcome.value) : failure('MDETERM', outcome.reason);
}

/** The array of a kernel result, one step for each item. */
function arrayOf(
  name: string,
  outcome: MatrixOutcome<Rectangle<number>>,
  context: FunctionContext
): ArrayValue | Stop {
  if (!outcome.ok) return failure(name, outcome.reason);
  const { rows, cols, items } = outcome.value;
  context.counter.step(items.length);
  return { kind: 'array', rows, cols, items: items.map(numberResult) };
}

/** MINVERSE: the inverse of a square matrix of numbers. */
function minverse(args: readonly FunctionArg[], context: FunctionContext): StackValue {
  const matrix = square(args[0]!, context, 'MINVERSE');
  if ('kind' in matrix) return matrix;
  return arrayOf('MINVERSE', inverse(matrix, context.counter), context);
}

/** MMULT: the product of two matrices of numbers. */
function mmult(args: readonly FunctionArg[], context: FunctionContext): StackValue {
  const one = shapeOf(args[0]!, 'MMULT');
  if ('kind' in one) return one;
  const two = shapeOf(args[1]!, 'MMULT');
  if ('kind' in two) return two;
  if (one.cols !== two.rows) return errorValue('#VALUE!');
  const reduced = oneResult(args, one, two, context);
  if (reduced !== undefined) return reduced;
  const left = readMatrix(args[0]!, one, context, 'MMULT');
  if ('kind' in left) return left;
  const right = readMatrix(args[1]!, two, context, 'MMULT');
  if ('kind' in right) return right;
  return arrayOf('MMULT', multiply(left, right, context.counter), context);
}

/** An entry with an array result: not calculated, with no read, where one value is expected. */
function arrayEntry(
  name: string,
  count: number,
  compute: (args: readonly FunctionArg[], context: FunctionContext) => StackValue
): FunctionEntry {
  const entry = eager(count, count, MANY, compute);
  return {
    ...entry,
    start(size, context) {
      if (context.kind === 'many') return entry.start(size, context);
      return { next: () => undefined, take: () => undefined, value: () => notCalculated(name) };
    },
  };
}

/** Each entry of the family, by its folded name. */
export function entries(): ReadonlyMap<string, FunctionEntry> {
  return new Map<string, FunctionEntry>([
    ['MDETERM', eager(1, 1, MANY, mdeterm)],
    ['MINVERSE', arrayEntry('MINVERSE', 1, minverse)],
    ['MMULT', { ...arrayEntry('MMULT', 2, mmult), canProject: true }],
  ]);
}
