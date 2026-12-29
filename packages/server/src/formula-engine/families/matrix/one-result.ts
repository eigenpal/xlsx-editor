/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.7.217 (MMULT), 18.17.7.166 (INDEX), 18.17.7.306 (SUM).
// A single result can use two vectors when the full product cannot fit a run.
// For one item, keep its row on the left and its column on the right.
// For the total, sum the left columns and the right rows. The dot product of
// those sums is the sum of all the entries, provided every operation is exact.
import { errorValue, numberResult } from '../../../formula/formula-values';
import { MAX_RUN_STEPS } from '../../engine-limits';
import type { StackValue } from '../../evaluate';
import type { FunctionArg, FunctionContext } from '../../functions/table';
import { notCalculated, scanDense, type Shape } from './read';
import { productSteps } from './weights';

/** Reduce only two dense ranges. Every cell still determines whether MMULT has a value. */
export function oneResult(
  args: readonly FunctionArg[],
  left: Shape,
  right: Shape,
  context: FunctionContext
): StackValue | undefined {
  const use = context.arrayUse;
  if (!use || args[0]?.kind !== 'reference' || args[1]?.kind !== 'reference') return undefined;
  const { counter } = context;
  const inner = left.cols;
  // A full product reads, keeps and checks each input. It creates and
  // converts every output (read.ts, kernels.ts, index.ts). Count also the
  // smallest weight of the products. Keep the usual route when it can fit.
  const minimum =
    2 * (left.rows * right.cols) +
    3 * (left.rows + right.cols) * inner +
    left.rows * productSteps(right.cols * inner, 1, 1);
  if (minimum <= MAX_RUN_STEPS) return undefined;

  const a: number[] = [],
    b: number[] = [];
  let whole = true;
  let maxLeft = 0,
    maxRight = 0;
  const read = (shape: Shape, which: 0 | 1) => {
    const kept = which === 0 ? a : b;
    return scanDense(args[which]!, shape, context, 'MMULT', (v, pos) => {
      if (v.kind === 'error') return v;
      if (v.kind !== 'number') return notCalculated('MMULT');
      // One visit per input, one extra step for each block of 16 numeric
      // comparisons and moves, and one for each retained component.
      if (pos % 16 === 0) counter.step();
      if (!Number.isSafeInteger(v.value)) whole = false;
      if (!whole) return undefined;
      if (which === 0) maxLeft = Math.max(maxLeft, Math.abs(v.value));
      else maxRight = Math.max(maxRight, Math.abs(v.value));
      const row = Math.floor(pos / shape.cols),
        col = pos % shape.cols;
      if (use.kind === 'item' && (which === 0 ? row + 1 !== use.row : col + 1 !== use.col))
        return undefined;
      const i = which === 0 ? col : row;
      if (kept.length === i) counter.step();
      const next = (kept[i] ?? 0) + v.value;
      if (!Number.isSafeInteger(next)) whole = false;
      kept[i] = next;
      return undefined;
    });
  };
  const stop = read(left, 0) ?? read(right, 1);
  if (stop) return stop;

  // Bound every dot product, the ordinary row-major sum and each partial
  // sum of the reduced calculation. Never change rounding for other inputs.
  const entries = use.kind === 'sum' ? left.rows * right.cols : 1;
  if (!whole || !Number.isSafeInteger(maxLeft * maxRight * inner * entries)) {
    // No shortcut applies. The complete product costs at least minimum,
    // which is greater than the entire run allowance.
    counter.step(minimum);
    return undefined;
  }
  if (use.kind === 'item' && (use.row > left.rows || use.col > right.cols))
    return errorValue('#REF!');
  counter.step(productSteps(a.length, 1, 1) + 1);
  let sum = 0;
  for (let i = 0; i < a.length; i++) sum += a[i]! * b[i]!;
  const result = numberResult(sum);
  if (use.kind === 'sum') return result;
  return { kind: 'array', rows: 1, cols: 1, items: [result], selectedAt: use };
}
