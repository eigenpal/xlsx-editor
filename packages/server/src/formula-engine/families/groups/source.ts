/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.2.7. Filter positions refer to source
// rows even when ranges start at different cells. A missing filter value
// excludes its row. Read existing positions, never the named grid.
import { errorValue, toLogical, type Stop } from '../../../formula/formula-values';
import type { FunctionContext } from '../../functions/table';
import {
  blockOf,
  readArea,
  newBlock,
  notCalculated,
  type Grid,
  type Block,
} from '../rearrange/grid';

const MAX_CELLS = 100000;

// Always retain the first two positions for automatic header detection.
// A filter over an entire column can select just a few scattered rows.
// Its compact row indices remain in source order for custom functions.
export function compact(mask: Grid | undefined, height: number, fc: FunctionContext, name: string) {
  if (!mask) return { index: undefined, mask: undefined };
  if (mask.cols !== 1 || mask.rows !== height) return errorValue('#VALUE!');
  const positions = new Map<number, number>([[0, 0]]);
  if (height > 1) positions.set(1, 1);
  let stop: Stop | undefined;
  const failure = readArea(mask, 0, 0, height, 1, fc, (r, _c, value) => {
    if (stop || r < 2) return;
    const use = toLogical(value);
    if (typeof use !== 'boolean') {
      stop = use;
      return;
    }
    if (!use) return;
    if (positions.size >= MAX_CELLS) {
      stop = notCalculated(name);
      return;
    }
    positions.set(r, 0);
  });
  if (failure) return failure;
  if (stop) return stop;
  const rows = [...positions.keys()].sort((a, b) => {
    fc.counter.step();
    return a - b;
  });
  rows.forEach((r, i) => positions.set(r, i));
  const filtered = materialize(mask, positions, fc, name);
  if (!('items' in filtered)) return filtered;
  return { index: positions, mask: filtered };
}

export function materialize(
  grid: Grid,
  index: Map<number, number> | undefined,
  fc: FunctionContext,
  name: string
): Block | Stop {
  const height = index?.size ?? grid.rows;
  if (height * grid.cols > MAX_CELLS || grid.cols > 64) return notCalculated(name);
  if (!index) return blockOf(grid, 0, 0, height, grid.cols, fc);
  const result = newBlock(height, grid.cols, fc);
  const stop = readArea(grid, 0, 0, grid.rows, grid.cols, fc, (r, c, value) => {
    const at = index.get(r);
    if (at === undefined) return;
    const i = at * grid.cols + c;
    result.items[i] = value;
    result.blank[i] = 0;
  });
  return stop ?? result;
}
