/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The Student t calls of the extra-tests family: T.DIST, T.DIST.2T, T.DIST.RT, T.INV, T.INV.2T
// and T.TEST. These dotted names have no subclause in ECMA-376 Part 1, 18.17.7. Each one is
// read as a form of TDIST (18.17.7.321), TINV (18.17.7.325) or TTEST (18.17.7.333). Each
// parameter takes one value, except the data of T.TEST (`../distributions/args.ts`).
//
// - degrees-freedom is truncated to an integer, and refused when its integer part is not definite.
//   A value below 1 gives #NUM!, as in TDIST.
// - T.DIST gives P(X <= x) for any real x when cumulative is TRUE, and the density
//   Γ((k+1)/2) / (√(kπ) Γ(k/2)) (1 + x²/k)^(-(k+1)/2) when it is FALSE. T.DIST.RT gives
//   P(X > x) for any real x. Each one comes from the TDIST kernel I_w(k/2, 1/2) with
//   w = k / (k + x²), which is P(|X| > |x|), so each tail keeps its precision.
// - T.DIST.2T is TDIST with two tails: #NUM! for x < 0.
// - T.INV seeks x with P(X <= x) = probability, and T.INV.2T seeks x with P(|X| > x) =
//   probability, as TINV does. Each gives #NUM! for a probability below 0 or above 1.
//   P(|X| > 0) is 1, so T.INV.2T gives 0 for a probability of 1. Another probability of 0 or 1
//   has no finite x and is refused: 18.17.7.325 states no error for that case.
// - T.TEST is TTEST, with the same refusals.
// - An inverse that does not converge gives #N/A, and a kernel that does not converge in its bound
//   is refused, as in the distributions family.
import { errorValue, numberResult, type Stop } from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import {
  eager,
  ONE,
  type FunctionArg,
  type FunctionContext,
  type FunctionEntry,
} from '../../functions/table';
import { degrees, logicalOf, numbersOf, refuse, stopOf } from '../distributions/args';
import { incompleteBeta, lnBeta, splitSquare, type Tails } from '../distributions/special';
import type { RunCounter } from '../../engine-limits';
import { alias, callReused } from './delegate';

/** P(X <= x) and P(X > x) for the Student t distribution of k >= 1 degrees of freedom. */
export function studentTails(x: number, k: number, counter: RunCounter): Tails | undefined {
  // w = k / (k + x²) = 1 / (1 + r²) with r = |x| / √k; I_w(k/2, 1/2) is P(|X| > |x|).
  const [w, v, lnW] = splitSquare(Math.abs(x) / Math.sqrt(k));
  const both = incompleteBeta(k / 2, 0.5, w, v, counter, lnW);
  if (both === undefined) return undefined;
  const beyond = both.lower / 2;
  const within = 0.5 + both.upper / 2;
  return x < 0 ? { lower: beyond, upper: within } : { lower: within, upper: beyond };
}

/** The density of the Student t distribution of k >= 1 degrees of freedom at x. */
export function studentDensity(x: number, k: number): number {
  // 1 / (√k B(k/2, 1/2)) (1 + r²)^(-(k+1)/2) with r = |x| / √k; ln(1 + r²) is 2 ln r past 1E+150.
  const r = Math.abs(x) / Math.sqrt(k);
  const lnSum = r > 1e150 ? 2 * Math.log(r) : Math.log1p(r * r);
  return Math.exp(-0.5 * Math.log(k) - lnBeta(k / 2, 0.5) - ((k + 1) / 2) * lnSum);
}

/** A number argument for a reused entry. */
const number = (value: number): FunctionArg => numberResult(value);

/**
 * The probability and the degrees of freedom of an inverse, or the value that ends it: 0 for the
 * probability `center` at x = 0.
 */
function inverseArgs(
  name: string,
  center: number,
  args: readonly FunctionArg[],
  context: FunctionContext
): readonly [number, number] | StackValue {
  const numbers = numbersOf(args, context);
  if (!Array.isArray(numbers)) return numbers;
  const [p, df] = numbers as [number, number];
  if (p < 0 || p > 1) return errorValue('#NUM!');
  const k = degrees(df);
  if (k === undefined) return refuse(name);
  if (k < 1) return errorValue('#NUM!');
  if (p === center) return numberResult(0);
  if (p === 0 || p === 1) return refuse(name);
  return [p, k];
}

/** The entries of the Student t calls, by folded name. */
export const STUDENT: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  [
    'T.DIST',
    eager(3, 3, ONE, (args, context) => {
      const stop = stopOf(args);
      if (stop) return stop;
      const numbers = numbersOf(args.slice(0, 2), context);
      if (!Array.isArray(numbers)) return numbers;
      const cumulative: boolean | Stop = logicalOf(args[2]!);
      if (typeof cumulative !== 'boolean') return cumulative;
      const [x, df] = numbers as [number, number];
      const k = degrees(df);
      if (k === undefined) return refuse('T.DIST');
      if (k < 1) return errorValue('#NUM!');
      if (!cumulative) return numberResult(studentDensity(x, k));
      const tails = studentTails(x, k, context.counter);
      return tails === undefined ? refuse('T.DIST') : numberResult(tails.lower);
    }),
  ],
  [
    'T.DIST.RT',
    eager(2, 2, ONE, (args, context) => {
      const numbers = numbersOf(args, context);
      if (!Array.isArray(numbers)) return numbers;
      const [x, df] = numbers as [number, number];
      const k = degrees(df);
      if (k === undefined) return refuse('T.DIST.RT');
      if (k < 1) return errorValue('#NUM!');
      const tails = studentTails(x, k, context.counter);
      return tails === undefined ? refuse('T.DIST.RT') : numberResult(tails.upper);
    }),
  ],
  [
    'T.DIST.2T',
    eager(2, 2, ONE, (args, context) => {
      const numbers = numbersOf(args, context);
      if (!Array.isArray(numbers)) return numbers;
      const [x, df] = numbers as [number, number];
      return callReused('T.DIST.2T', 'TDIST', [number(x), number(df), number(2)], context);
    }),
  ],
  [
    'T.INV',
    eager(2, 2, ONE, (args, context) => {
      const read = inverseArgs('T.INV', 0.5, args, context);
      if (!Array.isArray(read)) return read as StackValue;
      const [p, df] = read as readonly [number, number];
      // P(X <= x) = p is P(|X| > |x|) = 2 min(p, 1 - p), with the sign of p - 1/2.
      const lower = p < 0.5;
      const two = lower ? 2 * p : 2 * (1 - p);
      const root = callReused('T.INV', 'TINV', [number(two), number(df)], context);
      if (root.kind !== 'number' || !lower) return root;
      return numberResult(-root.value);
    }),
  ],
  [
    'T.INV.2T',
    eager(2, 2, ONE, (args, context) => {
      const read = inverseArgs('T.INV.2T', 1, args, context);
      if (!Array.isArray(read)) return read as StackValue;
      const [p, df] = read as readonly [number, number];
      return callReused('T.INV.2T', 'TINV', [number(p), number(df)], context);
    }),
  ],
  ['T.TEST', alias('T.TEST', 'TTEST')],
]);
