/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The functions that inspect a reference and read none of its cells: ROW (ECMA-376 Part 1,
// 18.17.7.281), COLUMN (18.17.7.42), ROWS (18.17.7.282), COLUMNS (18.17.7.43) and AREAS
// (18.17.7.10). The argument takes several values (18.17.2.4), so the evaluator gives the
// reference itself, and no cell of it is read or reported as an input.
//
// - ROW and COLUMN with no argument give the row or the column of the formula cell. A reference
//   of one row or one column gives its number. A reference of several rows or columns gives an
//   array (18.17.7.281, 18.17.7.42). Where one value is expected, that array gives its first
//   element (18.17.2.4). In an argument that takes several values, the array result is not
//   calculated.
// - ROWS and COLUMNS count the rows or the columns of a reference or an array. One value is a 1x1
//   array (18.17.2.4, design D4), so it counts 1.
// - AREAS counts the areas of a reference (18.17.2.3).
// - Several areas that are not contiguous give #REF! for ROW and COLUMN and #NULL! for ROWS and
//   COLUMNS (18.17.7.281, 18.17.7.42, 18.17.7.282, 18.17.7.43). Several areas that overlap or
//   touch have no stated result: not calculated (`areaShape`).
// - A value that is not a reference, for ROW, COLUMN and AREAS, has no stated result: not
//   calculated. An error or an unsupported argument stops the call.
import { errorValue, numberResult } from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import type { FunctionArg, FunctionContext, FunctionEntry } from '../../functions/table';
import { areaShape, notCalculated } from './values';

type Axis = 'row' | 'col';

/** An entry of one argument of `min` to 1 arguments that takes several values. */
function inspect(
  min: number,
  compute: (arg: FunctionArg | undefined, context: FunctionContext) => StackValue
): FunctionEntry {
  return {
    min,
    max: 1,
    kind: () => 'many',
    start(count, context) {
      let arg: FunctionArg | undefined;
      let taken = count === 0;
      return {
        next: () => (taken ? undefined : 0),
        take(_index, value) {
          arg = value;
          taken = true;
        },
        value: () => compute(arg, context),
      };
    },
  };
}

/** ROW or COLUMN: the 1-based row or column of the reference, or of the formula cell. */
function position(axis: Axis): FunctionEntry {
  const name = axis === 'row' ? 'ROW' : 'COLUMN';
  return inspect(0, (arg, context) => {
    context.counter.step();
    if (arg === undefined) {
      const at = context.position;
      if (!at) return notCalculated(name);
      return numberResult((axis === 'row' ? at.row : at.col) + 1);
    }
    if (arg === null) return notCalculated(name);
    if (arg.kind === 'unsupported' || arg.kind === 'error') return arg;
    if (arg.kind !== 'reference') return notCalculated(name);
    const shape = areaShape(arg, context.counter);
    if (shape.kind === 'gaps') return errorValue('#REF!');
    if (shape.kind === 'unknown') return notCalculated(name);
    const { area } = shape;
    const first = axis === 'row' ? area.top : area.left;
    const last = axis === 'row' ? area.bottom : area.right;
    // An array of several rows or columns is the first element where one value is expected.
    if (first !== last && context.kind === 'many') return notCalculated(name);
    return numberResult(first + 1);
  });
}

/** ROWS or COLUMNS: the count of rows or columns of a reference, an array, or one value. */
function count(axis: Axis): FunctionEntry {
  const name = axis === 'row' ? 'ROWS' : 'COLUMNS';
  return inspect(1, (arg, context) => {
    context.counter.step();
    if (arg === undefined || arg === null) return notCalculated(name);
    if (arg.kind === 'unsupported' || arg.kind === 'error') return arg;
    if (arg.kind === 'array') return numberResult(axis === 'row' ? arg.rows : arg.cols);
    if (arg.kind !== 'reference') return numberResult(1);
    const shape = areaShape(arg, context.counter);
    if (shape.kind === 'gaps') return errorValue('#NULL!');
    if (shape.kind === 'unknown') return notCalculated(name);
    const { area } = shape;
    return numberResult(axis === 'row' ? area.bottom - area.top + 1 : area.right - area.left + 1);
  });
}

/** AREAS: the count of areas of a reference. */
const AREAS = inspect(1, (arg, context) => {
  context.counter.step();
  if (arg === undefined || arg === null) return notCalculated('AREAS');
  if (arg.kind === 'unsupported' || arg.kind === 'error') return arg;
  if (arg.kind !== 'reference') return notCalculated('AREAS');
  return numberResult(arg.areas.length);
});

export const ROW = position('row');
export const COLUMN = position('col');
export const ROWS = count('row');
export const COLUMNS = count('col');
export { AREAS };
