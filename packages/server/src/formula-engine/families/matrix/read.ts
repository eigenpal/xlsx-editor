/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The dense arguments of the matrix functions and of the functions that take a full series:
// MDETERM, MINVERSE and MMULT (ECMA-376 Part 1, 18.17.7.207, 18.17.7.215 and 18.17.7.217),
// TRANSPOSE (18.17.7.327), and the known values of LINEST, LOGEST, TREND and GROWTH.
//
// - An argument is a reference of one area, an array, or one value. One value is a 1x1 array
//   (18.17.2.4: "that single-valued argument is treated as a 1x1 array"). A reference of
//   several areas has no stated matrix: not calculated.
// - The shape is known before any value is read, so a caller can check it first: the standard
//   states #VALUE! for a matrix that is not square, or for columns of array-1 other than rows of
//   array-2, with no condition on the values.
// - A reference gives its existing cells only, in sheet order, one step each. The walk stops at
//   the first position that holds no value, and the call is not calculated. So a reference to a
//   whole column costs its first cells only, and no list takes its size from an area.
// - A matrix of numbers: "Any cells in array are empty or contain text, the return value is
//   unspecified", and a logical value is not a number: each of these is not calculated. An error
//   in the matrix stops the call with that error. The first such value in sheet order decides.
import {
  unsupported,
  type CalculatedValue,
  type OperandValue,
  type Stop,
} from '../../../formula/formula-values';
import type { FunctionArg, FunctionContext } from '../../functions/table';
import type { Rectangle } from './kernels';

/** The refusal of a call that the standard leaves unspecified: the workbook keeps its value. */
export const notCalculated = (name: string): Stop => unsupported('function-not-calculated', name);

/** The rows and columns of an argument, and the sheet position of its first item. */
export interface Shape {
  readonly rows: number;
  readonly cols: number;
  readonly top: number;
  readonly left: number;
}

/** The shape of an argument, or the value that stops the call. */
export function shapeOf(arg: FunctionArg, name: string): Shape | Stop {
  if (arg === null) return notCalculated(name);
  if (arg.kind === 'unsupported' || arg.kind === 'error') return arg;
  if (arg.kind === 'array') return { rows: arg.rows, cols: arg.cols, top: 0, left: 0 };
  if (arg.kind !== 'reference') return { rows: 1, cols: 1, top: 0, left: 0 };
  if (arg.areas.length !== 1) return notCalculated(name);
  const area = arg.areas[0]!;
  return {
    rows: area.bottom - area.top + 1,
    cols: area.right - area.left + 1,
    top: area.top,
    left: area.left,
  };
}

/**
 * Each value of an argument that holds a value at every position, row by row, or the value that
 * stops the call. `visit` can stop the walk. Each value counts one step for the caller to keep it.
 */
export function visitDense(
  arg: FunctionArg,
  shape: Shape,
  context: FunctionContext,
  name: string,
  visit: (value: CalculatedValue) => Stop | undefined
): Stop | undefined {
  return scanDense(arg, shape, context, name, (value) => {
    context.counter.step();
    return visit(value);
  });
}

/** Visit the same positions without storing the matrix. The range reader
 * charges each visit. The caller charges each item that it keeps. */
export function scanDense(
  arg: FunctionArg,
  shape: Shape,
  context: FunctionContext,
  name: string,
  visit: (value: CalculatedValue, position: number) => Stop | undefined
): Stop | undefined {
  let next = 0;
  let stop: Stop | undefined;
  const take = (value: OperandValue, position: number): boolean => {
    if (value.kind === 'empty' || position !== next) stop = notCalculated(name);
    else {
      next += 1;
      stop = visit(value, position);
    }
    return stop === undefined;
  };
  if (arg === null || arg.kind === 'unsupported') return arg ?? notCalculated(name);
  if (arg.kind !== 'reference' && arg.kind !== 'array') {
    take(arg, 0);
    return stop;
  }
  const halted = context.values(arg, (value, row, col) =>
    take(value, (row - shape.top) * shape.cols + (col - shape.left))
  );
  return halted ?? stop ?? (next === shape.rows * shape.cols ? undefined : notCalculated(name));
}

/** A matrix of numbers at the shape, or the value that stops the call. */
export function readMatrix(
  arg: FunctionArg,
  shape: Shape,
  context: FunctionContext,
  name: string
): Rectangle<number> | Stop {
  const items: number[] = [];
  const stop = visitDense(arg, shape, context, name, (value) => {
    if (value.kind === 'error') return value;
    if (value.kind !== 'number') return notCalculated(name);
    items.push(value.value);
    return undefined;
  });
  return stop ?? { rows: shape.rows, cols: shape.cols, items };
}
