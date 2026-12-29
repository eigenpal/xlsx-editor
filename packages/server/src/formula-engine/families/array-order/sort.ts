/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// SORT and SORTBY: the lines of an array in the order of key values. ECMA-376 Part 1 does not
// define these names: they are extension functions of the identifier register. The family uses
// the types of 18.17.2.6, the order of the comparison operators of 18.17.2.2 (`order.ts`) and
// the error values of 18.17.3, and refuses every case whose result it cannot derive from them.
//
// SORT(array, [sort_index], [sort_order], [by_col]):
// - `array`: a grid (`grid.ts`). The lines are its rows, or its columns when `by_col` is true.
// - `sort_index`: the position of the key in each line, a whole number from 1 to the line
//   length; 1 when omitted. A list of several positions is not calculated.
// - `sort_order`: 1 ascending or -1 descending; 1 when omitted. Each other value, and a list of
//   orders, is not calculated.
// - `by_col`: a logical value (design D3); FALSE when omitted.
//
// SORTBY(array, by_array1, [sort_order1], by_array2, [sort_order2], ...):
// - Each `by_array` is one column with a value for each row of `array`, which sorts rows, or one
//   row with a value for each column, which sorts columns. All of them sort the same way. Any
//   other shape is not calculated. A later key orders only lines whose earlier keys are equal.
// - Each `sort_order` is as for SORT. An omitted `by_array` is not calculated.
//
// An error or an unsupported value as an argument itself stops the call (design D3). An error or
// a cell with no value in a key is not calculated (`order.ts`). Other values of `array` keep
// their type and place in their line; a cell with no value is the number 0 in the new array.
import type { Fold, FunctionContext } from '../../functions/table';
import {
  arrayEntry,
  isStop,
  itemAt,
  lineCount,
  lineLength,
  linesArray,
  logicalOption,
  notCalculated,
  option,
  orderOption,
  readGrid,
  wholeOption,
  type Grid,
} from './grid';
import { sortedLines, type SortKey } from './order';

/** The position of a key in a line: at most the cells of one reference area. */
const MAX_POSITION = 2 ** 34;

/** The values of position `at` of each line of `grid`. */
function keyOf(grid: Grid, byCol: boolean, at: number, order: 1 | -1): SortKey {
  const values = Array.from({ length: lineCount(grid, byCol) }, (_, line) =>
    itemAt(grid, byCol, line, at)
  );
  return { values, order };
}

const SORT_NAME = 'SORT';

function sortFold(name: string) {
  return (context: FunctionContext): Fold => {
    let index = 0;
    let grid: Grid | undefined;
    let position = 1;
    let order: 1 | -1 = 1;
    let byCol = false;
    return {
      take(arg) {
        const at = index++;
        if (at === 0) {
          const read = readGrid(arg, context, name);
          if (isStop(read)) return read;
          grid = read as Grid;
          return undefined;
        }
        if (at === 1) {
          const v = option(arg, context, name, (x) => wholeOption(x, 1, MAX_POSITION, name));
          if (isStop(v)) return v;
          if (v !== undefined) position = v as number;
          return undefined;
        }
        if (at === 2) {
          const v = option(arg, context, name, (x) => orderOption(x, name));
          if (isStop(v)) return v;
          if (v !== undefined) order = v as 1 | -1;
          return undefined;
        }
        const v = option(arg, context, name, logicalOption);
        if (isStop(v)) return v;
        if (v !== undefined) byCol = v as boolean;
        return undefined;
      },
      value() {
        const g = grid!;
        if (position > lineLength(g, byCol)) return notCalculated(name);
        const lines = sortedLines([keyOf(g, byCol, position - 1, order)], context, name);
        if (isStop(lines)) return lines;
        return linesArray(g, byCol, lines as number[], context);
      },
    };
  };
}

/** SORT: the array, then up to three options, each of which may be empty. */
export const SORT = arrayEntry(SORT_NAME, 1, 4, 1, () => 'many', sortFold(SORT_NAME));

const SORTBY_NAME = 'SORTBY';

/** The orientation of a key array against `grid`: by rows, by columns, or not a key. */
function orientation(grid: Grid, by: Grid): 'rows' | 'cols' | null {
  if (by.cols === 1 && by.rows === grid.rows) return 'rows';
  if (by.rows === 1 && by.cols === grid.cols) return 'cols';
  return null;
}

function sortByFold(context: FunctionContext): Fold {
  let index = 0;
  let grid: Grid | undefined;
  const keys: { by: Grid; order: 1 | -1 }[] = [];
  return {
    take(arg) {
      const at = index++;
      if (at === 0) {
        const read = readGrid(arg, context, SORTBY_NAME);
        if (isStop(read)) return read;
        grid = read as Grid;
        return undefined;
      }
      if (at % 2 === 1) {
        // An omitted key array is not calculated.
        if (arg === null) return notCalculated(SORTBY_NAME);
        const read = readGrid(arg, context, SORTBY_NAME);
        if (isStop(read)) return read;
        keys.push({ by: read as Grid, order: 1 });
        return undefined;
      }
      const v = option(arg, context, SORTBY_NAME, (x) => orderOption(x, SORTBY_NAME));
      if (isStop(v)) return v;
      if (v !== undefined) keys[keys.length - 1]!.order = v as 1 | -1;
      return undefined;
    },
    value() {
      const g = grid!;
      const ways = keys.map((k) => orientation(g, k.by));
      // A 1x1 array is a key of either way: the first key that has one way decides.
      const way = ways.find((w) => w !== null && !(g.rows === 1 && g.cols === 1)) ?? ways[0];
      if (way === null || way === undefined) return notCalculated(SORTBY_NAME);
      for (const k of keys) {
        const fits =
          way === 'rows'
            ? k.by.cols === 1 && k.by.rows === g.rows
            : k.by.rows === 1 && k.by.cols === g.cols;
        if (!fits) return notCalculated(SORTBY_NAME);
      }
      const byCol = way === 'cols';
      const sortKeys = keys.map((k) => ({ values: k.by.items, order: k.order }));
      const lines = sortedLines(sortKeys, context, SORTBY_NAME);
      if (isStop(lines)) return lines;
      return linesArray(g, byCol, lines as number[], context);
    },
  };
}

/**
 * SORTBY: the array, then pairs of a key array and its order. 18.17.2.4 states no count of
 * arguments: the family bounds a call at 255 arguments, so at 127 keys.
 */
export const SORTBY = arrayEntry(SORTBY_NAME, 2, 255, 2, () => 'many', sortByFold);
