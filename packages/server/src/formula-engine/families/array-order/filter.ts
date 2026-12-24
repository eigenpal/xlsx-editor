/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// FILTER(array, include, [if_empty]): the lines of an array whose include value is true.
// ECMA-376 Part 1 does not define this name: it is an extension function of the identifier
// register. The family uses the types of 18.17.2.6 and the logical reading of design D3, and
// refuses every case whose result it cannot derive from them.
//
// - `array`: a grid (`grid.ts`). `include`: one column with a value for each row of `array`,
//   which keeps rows, or one row with a value for each column, which keeps columns. Any other
//   shape is not calculated.
// - An include value is a logical value (design D3, 18.17.2.2): a number is true when it is not
//   0, and a cell with no value is false. A text depends on the locale (`text-conversion`). An
//   error in `include` has no stated result here: `function-not-calculated` with the name.
// - The kept lines keep their order and their values; a cell with no value is the number 0.
// - `if_empty` is read only when no line is kept, so its inputs are not read otherwise, as the
//   branches of IF are not (design D6, "Inputs"). Its value is the result: one value, or the
//   array of its grid. A cell with no value there is not calculated. When no line is kept and no
//   `if_empty` is given, the result is not an error value of 18.17.3: `function-not-calculated`.
// - An error or an unsupported value as `array` or `include` itself stops the call (design D3).
import { toLogical, type Stop } from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import type { FunctionArg, FunctionContext, FunctionEntry } from '../../functions/table';
import { isStop, linesArray, notCalculated, readGrid, settled, type Grid } from './grid';

const NAME = 'FILTER';

/** The kept lines, and whether they are columns, or the value that stops the call. */
function kept(
  grid: Grid,
  include: Grid,
  context: FunctionContext
): { lines: number[]; byCol: boolean } | Stop {
  let byCol: boolean;
  if (include.cols === 1 && include.rows === grid.rows) byCol = false;
  else if (include.rows === 1 && include.cols === grid.cols) byCol = true;
  else return notCalculated(NAME);
  context.counter.step(include.items.length);
  const lines: number[] = [];
  for (let line = 0; line < include.items.length; line += 1) {
    const v = include.items[line]!;
    if (v !== null && v.kind === 'error') return notCalculated(NAME);
    const keep = toLogical(v ?? { kind: 'empty' });
    if (typeof keep !== 'boolean') return keep;
    if (keep) lines.push(line);
  }
  return { lines, byCol };
}

/** The value of `if_empty`: one value, or the array of its grid. */
function ifEmpty(arg: FunctionArg, context: FunctionContext): StackValue {
  const grid = readGrid(arg, context, NAME);
  if (isStop(grid)) return grid;
  const g = grid as Grid;
  if (g.items.some((v) => v === null)) return notCalculated(NAME);
  if (g.rows === 1 && g.cols === 1) return g.items[0]!;
  return linesArray(
    g,
    false,
    Array.from({ length: g.rows }, (_, i) => i),
    context
  );
}

/** FILTER: two or three arguments, none of which may be empty. */
export const FILTER: FunctionEntry = {
  elementwise: [1],
  min: 2,
  max: 3,
  kind: () => 'many',
  start(count, context) {
    if (context.kind !== 'many') return settled(notCalculated(NAME));
    let grid: Grid | undefined;
    let result: StackValue | undefined;
    let needEmpty = false;
    let taken = 0;
    return {
      next() {
        if (result !== undefined) return undefined;
        if (taken < 2) return taken;
        return needEmpty && taken === 2 ? 2 : undefined;
      },
      take(index, value) {
        taken = index + 1;
        if (index === 0) {
          const read = readGrid(value, context, NAME);
          if (isStop(read)) result = read;
          else grid = read as Grid;
          return;
        }
        if (index === 1) {
          const include = readGrid(value, context, NAME);
          if (isStop(include)) {
            result = include;
            return;
          }
          const k = kept(grid!, include as Grid, context);
          if (isStop(k)) result = k;
          else {
            const { lines, byCol } = k as { lines: number[]; byCol: boolean };
            if (lines.length > 0) result = linesArray(grid!, byCol, lines, context);
            else if (count === 3) needEmpty = true;
            else result = notCalculated(NAME);
          }
          return;
        }
        result = ifEmpty(value, context);
      },
      value: () => result ?? notCalculated(NAME),
    };
  },
};
