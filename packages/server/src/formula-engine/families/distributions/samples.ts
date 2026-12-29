/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The sample tests of the distributions family (server-workbook-calculation task 4.4): CHITEST
// (ECMA-376 Part 1, 18.17.7.38), FTEST (18.17.7.128) and TTEST (18.17.7.333). Their data
// arguments take several values; the other arguments take one value (`args.ts`).
//
// - Data. A reference of one area gives its existing cells, one step each (`range-reads.ts`), and
//   an array its items. A reference of several areas is refused. An error in the data stops the
//   call, in argument order.
// - CHITEST pairs the cells of actual-range and expected-range by their position, so each
//   position must hold a number: an empty cell, a text or a logical value is refused. It gives #N/A
//   when the two ranges have a different number of data points (18.17.7.38). The same count in a
//   different shape, a single cell, and a negative expected value have no evidence and are refused.
//   An expected value of 0 divides by zero: #DIV/0! (18.17.3). The statistic Σ (A - E)² / E has
//   (r - 1)(c - 1) degrees of freedom, or c - 1 for one row, or r - 1 for one column, and the
//   result is the upper chi-squared probability.
// - FTEST skips text, logical values and empty cells in its arrays and references, and includes 0
//   (18.17.7.128). A number written as the argument, fewer than 2 values, or a variance of 0
//   leave the result unspecified: the call is refused. The result is twice the
//   smaller tail of the F distribution of var1/var2 with n1 - 1 and n2 - 1 degrees of freedom.
// - TTEST truncates distribution-tails and test-type, and gives #NUM! for tails other than 1 or 2
//   and a test type other than 1, 2 or 3 (18.17.7.333). Type 1 pairs the data by position, as
//   CHITEST does, and a different count of values is refused. Type 2 pools the variances, with
//   n1 + n2 - 2 degrees of freedom; it skips empty cells, and refuses text and logical values,
//   which 18.17.7.333 does not describe. Type 3 uses unequal variances
//   and the fractional degrees of freedom of the Welch test. A sample with
//   fewer than two values is refused. A standard error of zero gives #DIV/0!.
// - Keep the sum and sum of squares in binary units. Charge each square. The
//   pairs of CHITEST and of a paired TTEST keep one map entry for each existing cell that the
//   first argument gives, and each such cell counted its step when it was read.
import { errorValue, numberResult, type Stop } from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import {
  eager,
  type FunctionArg,
  type FunctionContext,
  type FunctionEntry,
} from '../../functions/table';
import { degrees, numbersOf, refuse, stopOf } from './args';
import { coefficient, Moments, ratio, rootRatio } from '../reductions/binary';
import { incompleteBeta, incompleteGamma, splitSquare } from './special';

/** The numbers of a data argument by their position, row by row, and its shape. */
interface Grid {
  readonly rows: number;
  readonly cols: number;
  readonly values: Map<number, number>;
}

/** The shape of a data argument: an array, or a reference of one area; undefined otherwise. */
function shapeOf(
  arg: FunctionArg
): { rows: number; cols: number; top: number; left: number } | undefined {
  if (arg === null) return undefined;
  if (arg.kind === 'array') return { rows: arg.rows, cols: arg.cols, top: 0, left: 0 };
  if (arg.kind !== 'reference' || arg.areas.length !== 1) return undefined;
  const area = arg.areas[0]!;
  return {
    rows: area.bottom - area.top + 1,
    cols: area.right - area.left + 1,
    top: area.top,
    left: area.left,
  };
}

/** Each number of a data argument by its position, or the value that stops the call. */
function gridOf(name: string, arg: FunctionArg, context: FunctionContext): Grid | Stop {
  const shape = shapeOf(arg);
  if (shape === undefined) return refuse(name);
  const values = new Map<number, number>();
  let stop: Stop | undefined;
  const unsupported = context.values(arg!, (value, row, col) => {
    if (value.kind === 'error') stop = value;
    else if (value.kind !== 'number') stop = refuse(name);
    else values.set((row - shape.top) * shape.cols + (col - shape.left), value.value);
    return stop === undefined;
  });
  return unsupported ?? stop ?? { rows: shape.rows, cols: shape.cols, values };
}

/**
 * The moments of one data argument, an array or a reference of one area: numbers count; empty
 * cells are skipped; text and logical values are skipped (`skipText`) or refuse the call. Any
 * other argument refuses the call.
 */
function momentsOf(
  name: string,
  arg: FunctionArg,
  context: FunctionContext,
  skipText: boolean
): Moments | Stop {
  const moments = new Moments();
  if (arg === null) return refuse(name);
  // An error or unsupported argument already stopped the call (`stopOf`).
  if (arg.kind !== 'array' && arg.kind !== 'reference') return refuse(name);
  if (arg.kind === 'reference' && arg.areas.length !== 1) return refuse(name);
  let stop: Stop | undefined;
  const unsupported = context.values(arg, (value) => {
    if (value.kind === 'number') {
      context.counter.step();
      moments.add(value.value, true);
    } else if (value.kind === 'error') stop = value;
    else if (value.kind !== 'empty' && !skipText) stop = refuse(name);
    return stop === undefined;
  });
  return unsupported ?? stop ?? moments;
}

/** The two-tailed or one-tailed Student t probability of |t| with k degrees of freedom. */
function tProbability(name: string, t: number, k: number, tails: number, context: FunctionContext) {
  // w = k / (k + t²) = 1 / (1 + r²) with r = t / √k.
  const [w, v, lnW] = splitSquare(t / Math.sqrt(k));
  const both = incompleteBeta(k / 2, 0.5, w, v, context.counter, lnW);
  if (both === undefined) return refuse(name);
  return numberResult(tails === 2 ? both.lower : both.lower / 2);
}

/** Every position of a grid holds a number. */
const full = (grid: Grid) => grid.values.size === grid.rows * grid.cols;

/** CHITEST: the upper chi-squared probability of the statistic of two paired grids. */
function chiTest(args: readonly FunctionArg[], context: FunctionContext): StackValue {
  const stop = stopOf(args);
  if (stop) return stop;
  const actual = gridOf('CHITEST', args[0]!, context);
  if (!('values' in actual)) return actual;
  const expected = gridOf('CHITEST', args[1]!, context);
  if (!('values' in expected)) return expected;
  if (actual.rows * actual.cols !== expected.rows * expected.cols) return errorValue('#N/A');
  if (actual.rows !== expected.rows || !full(actual) || !full(expected)) return refuse('CHITEST');
  const { rows, cols } = actual;
  if (rows === 1 && cols === 1) return refuse('CHITEST');
  let statistic = 0;
  for (const [position, e] of expected.values) {
    context.counter.step();
    if (e < 0) return refuse('CHITEST');
    if (e === 0) return errorValue('#DIV/0!');
    const d = actual.values.get(position)! - e;
    statistic += d * (d / e);
  }
  const df = rows > 1 && cols > 1 ? (rows - 1) * (cols - 1) : Math.max(rows, cols) - 1;
  const tails = incompleteGamma(df / 2, statistic / 2, context.counter);
  return tails === undefined ? refuse('CHITEST') : numberResult(tails.upper);
}

/** FTEST: twice the smaller F tail of the ratio of the two sample variances. */
function fTest(args: readonly FunctionArg[], context: FunctionContext): StackValue {
  const stop = stopOf(args);
  if (stop) return stop;
  const one = momentsOf('FTEST', args[0]!, context, true);
  if (!(one instanceof Moments)) return one;
  const two = momentsOf('FTEST', args[1]!, context, true);
  if (!(two instanceof Moments)) return two;
  const result = varianceProbability(one, two, context);
  return typeof result === 'number' ? numberResult(result) : refuse('FTEST');
}

export function varianceProbability(
  one: Moments,
  two: Moments,
  context: FunctionContext
): number | 'unspecified' | 'kernel' {
  if (one.count < 2 || two.count < 2) return 'unspecified';
  // ECMA-376 Part 1, 18.17.7.128. Use the exact ratio of the two
  // centered sums of squares in the argument of the beta integral.
  const first = one.centered * BigInt(two.count);
  const second = two.centered * BigInt(one.count);
  if (first === 0n || second === 0n) return 'unspecified';
  const [small, large, a, b] =
    first <= second
      ? ([first, second, one.count - 1, two.count - 1] as const)
      : ([second, first, two.count - 1, one.count - 1] as const);
  const w = ratio(small, small + large);
  // An extreme ratio may round to zero while its square root is representable.
  const logW = w < 1e-300 ? 2 * Math.log(rootRatio(small, small + large)) : undefined;
  const tails = incompleteBeta(a / 2, b / 2, w, 1 - w, context.counter, logW);
  if (tails === undefined) return 'kernel';
  return Math.min(1, 2 * Math.min(tails.lower, tails.upper));
}

/** TTEST: the Student t probability of a paired, pooled or unequal-variance test. */
function tTest(args: readonly FunctionArg[], context: FunctionContext): StackValue {
  const stop = stopOf(args);
  if (stop) return stop;
  const numbers = numbersOf(args.slice(2), context);
  if (!Array.isArray(numbers)) return numbers;
  const tails = degrees(numbers[0]!);
  const type = degrees(numbers[1]!);
  if (tails === undefined || type === undefined) return refuse('TTEST');
  if ((tails !== 1 && tails !== 2) || (type !== 1 && type !== 2 && type !== 3))
    return errorValue('#NUM!');
  if (type === 1) {
    const one = gridOf('TTEST', args[0]!, context);
    if (!('values' in one)) return one;
    const two = gridOf('TTEST', args[1]!, context);
    if (!('values' in two)) return two;
    if (one.rows !== two.rows || one.cols !== two.cols || !full(one) || !full(two))
      return refuse('TTEST');
    const differences = new Moments();
    for (const [position, a] of one.values) {
      context.counter.step();
      differences.addUnits(coefficient(a) - coefficient(two.values.get(position)!), true);
    }
    if (differences.count < 2) return refuse('TTEST');
    const spread = differences.centered;
    if (spread === 0n) return errorValue('#DIV/0!');
    const df = differences.count - 1;
    const t = rootRatio(differences.units ** 2n * BigInt(df), spread);
    return tProbability('TTEST', t, df, tails, context);
  }
  const one = momentsOf('TTEST', args[0]!, context, false);
  if (!(one instanceof Moments)) return one;
  const two = momentsOf('TTEST', args[1]!, context, false);
  if (!(two instanceof Moments)) return two;
  if (one.count < 2 || two.count < 2) return refuse('TTEST');
  const x = BigInt(one.count);
  const y = BigInt(two.count);
  const delta = one.units * y - two.units * x;
  const left = one.centered;
  const right = two.centered;
  if (!left && !right) return errorValue('#DIV/0!');
  if (type === 2) {
    const df = x + y - 2n;
    const t = rootRatio(delta ** 2n * df, (left * y + right * x) * (x + y));
    return tProbability('TTEST', t, Number(df), tails, context);
  }
  // ECMA-376 Part 1, 18.17.7.333, test type 3. Use a common denominator
  // for the two contributions to the squared standard error, s1²/x and s2²/y.
  const m = x - 1n;
  const n = y - 1n;
  const u = left * y * y * n;
  const v = right * x * x * m;
  const t = rootRatio(delta ** 2n * m * n, u + v);
  const df = ratio((u + v) ** 2n * m * n, u * u * n + v * v * m);
  return tProbability('TTEST', t, df, tails, context);
}

/** The parameter kinds of a call whose first two arguments are data. */
const DATA = (index: number) => (index < 2 ? 'many' : 'one');

/** The entries of the sample tests, by folded name. */
export const SAMPLES: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  ['CHITEST', eager(2, 2, DATA, chiTest)],
  ['FTEST', eager(2, 2, DATA, fTest)],
  ['TTEST', eager(4, 4, DATA, tTest)],
]);
