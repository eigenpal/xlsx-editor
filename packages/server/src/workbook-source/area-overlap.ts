/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Whether two cell ranges of one sheet overlap, for the master ranges of shared formulas: master
// cell references on the same sheet shall not overlap (`CT_CellFormula`, ECMA-376 Part 1,
// 18.3.1.40). Private to `workbook-source`. Core has its own copy in its cached results write;
// the shared range tests keep both readings equal.
//
// The check is a generator of the sheet reader: it yields one step before each bounded chunk of
// work, and the caller charges each step and can stop at any of them. A stopped check keeps no
// state, so a retry starts again. The work is `n log n` for `n` ranges, whatever their size:
// - collection: a step before each `STEP_UNITS` ranges read from the masters;
// - ordering by top row: a bottom-up merge sort, a step before each `STEP_UNITS` positions moved;
// - construction: a segment tree over the column span of the ranges, a step before each
//   `STEP_ENTRIES` entries allocated; at most 65,536 entries for the 16,384 columns;
// - sweep: a step before each range, which reads at most two root-to-leaf paths of the tree.
import type { CellArea } from '../formula-engine/source';

/** Ranges read or positions moved between two steps. */
export const STEP_UNITS = 32;
/** Column index entries reserved per step before allocation. */
export const STEP_ENTRIES = 1024;

/**
 * Whether two master ranges share a cell, one step at a time. The ranges are ordered by top row;
 * a segment tree over their columns keeps the greatest bottom row of the earlier ranges in each
 * column, so a range meets an earlier one when its columns hold a bottom row at or below its top.
 */
export function* overlapSteps(
  masters: Iterable<{ readonly area: CellArea }>
): Generator<undefined, boolean> {
  const areas: CellArea[] = [];
  let order: number[] = [];
  let first = Number.POSITIVE_INFINITY;
  let last = -1;
  for (const { area } of masters) {
    if (areas.length % STEP_UNITS === 0) yield undefined;
    order.push(areas.length);
    areas.push(area);
    first = Math.min(first, area.left);
    last = Math.max(last, area.right);
  }
  const n = areas.length;
  if (n < 2) return false;
  for (let width = 1; width < n; width *= 2) {
    const next: number[] = [];
    for (let lo = 0; lo < n; lo += 2 * width) {
      const mid = Math.min(lo + width, n);
      const hi = Math.min(lo + 2 * width, n);
      let a = lo;
      let b = mid;
      while (a < mid || b < hi) {
        if (next.length % STEP_UNITS === 0) yield undefined;
        const takeA = b >= hi || (a < mid && areas[order[a]!]!.top <= areas[order[b]!]!.top);
        next.push(takeA ? order[a++]! : order[b++]!);
      }
    }
    order = next;
  }
  let size = 1;
  while (size < last - first + 1) size *= 2;
  for (let entries = 0; entries < 4 * size; entries += STEP_ENTRIES) yield undefined;
  // `low[n]`: the greatest bottom row + 1 in the columns of node `n`; `tag[n]`: one that covers
  // them all. 0 is none, so a new array needs no fill.
  const low = new Int32Array(2 * size);
  const tag = new Int32Array(2 * size);
  const query = (n: number, l: number, r: number, from: number, to: number): number => {
    if (to < l || r < from) return 0;
    if (from <= l && r <= to) return low[n]!;
    const m = (l + r) >> 1;
    return Math.max(tag[n]!, query(2 * n, l, m, from, to), query(2 * n + 1, m + 1, r, from, to));
  };
  const update = (n: number, l: number, r: number, from: number, to: number, v: number): void => {
    if (to < l || r < from) return;
    if (from <= l && r <= to) {
      low[n] = Math.max(low[n]!, v);
      tag[n] = Math.max(tag[n]!, v);
      return;
    }
    const m = (l + r) >> 1;
    update(2 * n, l, m, from, to, v);
    update(2 * n + 1, m + 1, r, from, to, v);
    low[n] = Math.max(tag[n]!, low[2 * n]!, low[2 * n + 1]!);
  };
  for (const i of order) {
    yield undefined;
    const a = areas[i]!;
    const from = a.left - first;
    const to = a.right - first;
    if (query(1, 0, size - 1, from, to) > a.top) return true;
    update(1, 0, size - 1, from, to, a.bottom + 1);
  }
  return false;
}
