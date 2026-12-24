/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// TRANSPOSE (ECMA-376 Part 1, 18.17.7.327): a new array whose row r and column c hold the value
// of row c and column r of `array` ("copying the first row of the existing array to the first
// column of the new array, the second row of the existing array as the second column of the new
// array, and so on").
//
// - Array results only where several values are expected. The subclause requires that "The
//   formula containing the call to TRANSPOSE shall be an array formula in a range that has the
//   same number of rows and columns, respectively, as array has columns and rows". A connected
//   run refuses an array formula (`outside-subset` `array-formula`, `run.ts`) and places no
//   spill. So the entry gives its array only to an argument that takes several values, such as
//   the argument of SUM or the array of INDEX. Where one value is expected, such as the value of
//   a cell or an argument of one value, the call is `function-not-calculated` with the name and
//   reads no argument. The first value of 18.17.2.7 ("the designated cell takes on the first of
//   those values") is never given in place of the array that the subclause requires.
// - `array`: a reference of one area, an array, or one value as a 1x1 array. A reference of
//   several areas has no stated result: `function-not-calculated` with the name. An error or an
//   unsupported value as the argument itself stops the call. An error inside a reference or an
//   array is a value of the new array, in its transposed place.
// - An empty cell: the subclause copies values and states no value for a cell that has none. A 0
//   in its place changes the result of AVERAGE, COUNT or MIN around the call, and an array holds
//   no empty item. So a reference with an empty cell is not calculated.
// - Work and storage: the walk of a reference reads its existing cells in sheet order and stops
//   at the first empty position (`visitDense`). The call counts one step to keep each value,
//   and then the moves to their new places. So the storage depends on the cells that exist, never on the area.
import { unsupported, type CalculatedValue, type Stop } from '../../../formula/formula-values';
import type { ArrayValue, StackValue } from '../../evaluate';
import type {
  ArgumentKind,
  FunctionCall,
  FunctionContext,
  FunctionEntry,
} from '../../functions/table';
import { shapeOf, visitDense } from '../matrix/read';
import { lightSteps } from '../matrix/weights';

const NAME = 'TRANSPOSE';

/** The value of a form that the engine does not calculate. */
const notCalculated = () => unsupported('function-not-calculated', NAME);

/** A call that has its value now and reads no argument. */
const settled = (value: StackValue): FunctionCall => ({
  next: () => undefined,
  take: () => undefined,
  value: () => value,
});

/** The new array of `source`: an array, a reference of one area, or one value. */
export function transposed(source: StackValue, context: FunctionContext): ArrayValue | Stop {
  const shape = shapeOf(source, NAME);
  if ('kind' in shape) return shape;
  const kept: CalculatedValue[] = [];
  const stop = visitDense(source, shape, context, NAME, (value) => void kept.push(value));
  if (stop) return stop;
  const { rows, cols } = shape;
  context.counter.step(lightSteps(kept.length));
  const items: CalculatedValue[] = [];
  for (let c = 0; c < cols; c += 1)
    for (let r = 0; r < rows; r += 1) items.push(kept[r * cols + c]!);
  return { kind: 'array', rows: cols, cols: rows, items };
}

/** TRANSPOSE: one argument that takes several values. */
export const TRANSPOSE: FunctionEntry = {
  min: 1,
  max: 1,
  kind: (): ArgumentKind => 'many',
  start(count, context) {
    // Where one value is expected, the array that the subclause requires has no place.
    if (count !== 1 || context.kind !== 'many') return settled(notCalculated());
    let source: StackValue | undefined;
    return {
      next: () => (source === undefined ? 0 : undefined),
      take: (_index, value) => {
        // The entry allows no empty argument, so `value` is never null.
        source = value ?? notCalculated();
      },
      value: () => transposed(source ?? notCalculated(), context),
    };
  },
};
