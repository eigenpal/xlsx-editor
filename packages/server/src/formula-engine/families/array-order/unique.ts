/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// UNIQUE(array, [by_col], [exactly_once]): the distinct lines of an array, in the order of their
// first place. ECMA-376 Part 1 does not define this name: it is an extension function of the
// identifier register. The family derives each result from the types of 18.17.2.6 and the
// equal-to operator of 18.17.2.2, and refuses every other case.
//
// - `array`: a grid (`grid.ts`). The lines are its rows, or its columns when `by_col` is true.
// - Two lines are the same when each pair of values in the same place is equal as `=` compares
//   them (design D3): two numbers by value, two texts by their ASCII upper case, two logical
//   values by value, and values of two types never. A text outside ASCII depends on the locale:
//   `text-locale`. An error or a cell with no value has no stated equality here: the call is
//   `function-not-calculated` with the name.
// - `by_col` and `exactly_once`: logical values (design D3), FALSE when omitted. With
//   `exactly_once`, only the lines that occur once remain. When no line remains, the result is
//   not an error value of 18.17.3: the call is `function-not-calculated`.
// - A kept line keeps the values of its first place, so `"a"` before `"A"` keeps `"a"`.
// - Work: one step for each value of each line for its key, then the new array (`linesArray`).
//   The keys are held in a map, one entry for each distinct line.
import {
  asciiUpper,
  isAsciiText,
  unsupported,
  type CalculatedValue,
  type Stop,
} from '../../../formula/formula-values';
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
  readGrid,
  type Grid,
} from './grid';

const NAME = 'UNIQUE';

/** The key of one value as `=` compares it, or the value that stops the call. */
function keyOf(value: CalculatedValue | null): string | Stop {
  if (value === null || value.kind === 'error') return notCalculated(NAME);
  switch (value.kind) {
    case 'number':
      // 0 and -0 are equal, and String gives "0" for both.
      return `n${String(value.value)}`;
    case 'boolean':
      return value.value ? 'b1' : 'b0';
    case 'string':
      return isAsciiText(value.text) ? `s${asciiUpper(value.text)}` : unsupported('text-locale');
  }
}

/** The key of each line of `grid`, or the value that stops the call. */
function lineKeys(grid: Grid, byCol: boolean, context: FunctionContext): string[] | Stop {
  const length = lineLength(grid, byCol);
  const keys: string[] = [];
  for (let line = 0; line < lineCount(grid, byCol); line += 1) {
    context.counter.step(length);
    const parts: string[] = [];
    for (let at = 0; at < length; at += 1) {
      const k = keyOf(itemAt(grid, byCol, line, at));
      if (typeof k !== 'string') return k;
      parts.push(k);
    }
    keys.push(JSON.stringify(parts));
  }
  return keys;
}

function uniqueFold(context: FunctionContext): Fold {
  let index = 0;
  let grid: Grid | undefined;
  let byCol = false;
  let once = false;
  return {
    take(arg) {
      const at = index++;
      if (at === 0) {
        const read = readGrid(arg, context, NAME);
        if (isStop(read)) return read;
        grid = read as Grid;
        return undefined;
      }
      const v = option(arg, context, NAME, logicalOption);
      if (isStop(v)) return v;
      if (v !== undefined) {
        if (at === 1) byCol = v as boolean;
        else once = v as boolean;
      }
      return undefined;
    },
    value() {
      const g = grid!;
      const keys = lineKeys(g, byCol, context);
      if (isStop(keys)) return keys;
      const counts = new Map<string, number>();
      for (const k of keys as string[]) counts.set(k, (counts.get(k) ?? 0) + 1);
      const seen = new Set<string>();
      const lines: number[] = [];
      (keys as string[]).forEach((k, line) => {
        if (seen.has(k)) return;
        seen.add(k);
        if (!once || counts.get(k) === 1) lines.push(line);
      });
      if (lines.length === 0) return notCalculated(NAME);
      return linesArray(g, byCol, lines, context);
    },
  };
}

/** UNIQUE: the array, then up to two logical options, each of which may be empty. */
export const UNIQUE = arrayEntry(NAME, 1, 3, 1, () => 'many', uniqueFold);
