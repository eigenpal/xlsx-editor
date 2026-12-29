/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The paired extension spellings of the extra moments family: COVARIANCE.P, COVARIANCE.S and FORECAST.LINEAR. None is a predefined function name of
// ECMA-376 Part 1, 18.17.2.4. Each follows the statements of the nearest predefined function,
// and every case that those statements leave unspecified is `function-not-calculated` with the
// name.
//
// - COVARIANCE.P follows COVAR (18.17.7.63): `sum((x - mx)(y - my)) / n`. COVARIANCE.S has no
//   predefined counterpart: the same sum divided by `n - 1`, the sample divisor of VAR
//   (18.17.7.338).
// - FORECAST.LINEAR(x, known-ys, known-xs) follows FORECAST (18.17.7.126): `a + b x`, with
//   `b = sum((x - mx)(y - my)) / sum((x - mx)^2)` and `a = my - b mx`.
// - Each set is a reference of one area, an array, or one number written in its place
//   (18.17.2.4). "If an array or reference argument contains text, logical values, or empty
//   cells, those values are ignored" (18.17.7.63); FORECAST states no other rule, so its sets
//   read the same. An error inside a set stops the call. Another value written in the place of
//   a set is not calculated.
// - Not calculated, as unspecified: sets of a different count of data points, sets with no pair,
//   a position where only one set holds a number (`pairWith`), COVARIANCE.S of one pair, and
//   known-xs with a variance of 0 (equal numbers, detected exactly).
//
// The cross products keep the full differences from the means until the final rounding.
//
// Work: each argument goes in order, and the first value that stops the call ends it. Each kept
// value and each pass over the pairs counts on the run counter before the work.
import { numberResult, type OperandValue, type Stop } from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import { fit } from '../regression/fit';
import type { FunctionContext, FunctionEntry } from '../../functions/table';
import {
  fixed,
  notCalculated,
  numberOnly,
  oneNumber,
  pairWith,
  readGrid,
  type Grid,
  type GridRule,
  type Pairs,
  type Reading,
} from '../regression/values';

/** The reading of a set: numbers inside; a number written in its place; else refused. */
function setRule(name: string): GridRule {
  return {
    direct: (value: OperandValue): Reading => {
      if (value.kind === 'number') return value.value;
      return value.kind === 'error' ? value : notCalculated(name);
    },
    inside: numberOnly,
  };
}

/** An entry of `lead` one-value numbers, then two sets paired by position. */
function paired(
  name: string,
  lead: 0 | 1,
  result: (pairs: Pairs, context: FunctionContext, x: number) => StackValue
): FunctionEntry {
  const rule = setRule(name);
  return fixed(
    2 + lead,
    2 + lead,
    (index) => (index < lead ? 'one' : 'many'),
    (context) => {
      let x = 0;
      let first: Grid | undefined;
      let pairs: Pairs | undefined;
      return {
        take(index, value): Stop | undefined {
          if (index < lead) {
            const n = oneNumber(value, context, name);
            if (typeof n !== 'number') return n;
            x = n;
            return undefined;
          }
          if (first === undefined) {
            const grid = readGrid(value, context, rule, name);
            if ('kind' in grid) return grid;
            first = grid;
            return undefined;
          }
          const both = pairWith(first, value, context, rule, name);
          if ('kind' in both) return both;
          pairs = both;
          return undefined;
        },
        value: () =>
          pairs && pairs.xs.length > 0 ? result(pairs, context, x) : notCalculated(name),
      };
    }
  );
}

/** The covariance with `n - lost` as the divisor. */
function covariance(name: string, lost: 0 | 1) {
  return (pairs: Pairs, context: FunctionContext): StackValue => {
    const n = pairs.xs.length;
    if (n - lost <= 0) return notCalculated(name);
    return numberResult(fit(pairs, context.counter).covariance(lost));
  };
}

/**
 * FORECAST.LINEAR: the pairs hold the known-ys in `xs` and the known-xs in `ys`, in the order of
 * the call, so the line takes x from `ys` and y from `xs`.
 */
function forecastLinear(pairs: Pairs, context: FunctionContext, x: number): StackValue {
  const line = fit({ xs: pairs.ys, ys: pairs.xs }, context.counter);
  return line.flatX ? notCalculated('FORECAST.LINEAR') : numberResult(line.predict(x));
}

/** The paired entries of the family, by folded name. */
export const PAIRED_FUNCTIONS: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  ['COVARIANCE.P', paired('COVARIANCE.P', 0, covariance('COVARIANCE.P', 0))],
  ['COVARIANCE.S', paired('COVARIANCE.S', 0, covariance('COVARIANCE.S', 1))],
  ['FORECAST.LINEAR', paired('FORECAST.LINEAR', 1, forecastLinear)],
]);
