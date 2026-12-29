/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The chi-squared calls of the extra-tests family: CHISQ.DIST, CHISQ.DIST.RT, CHISQ.INV,
// CHISQ.INV.RT and CHISQ.TEST. These dotted names have no subclause in ECMA-376 Part 1, 18.17.7.
// Each one is read as a form of CHIDIST (18.17.7.36), CHIINV (18.17.7.37) or CHITEST
// (18.17.7.38). Each parameter takes one value, except the data of CHISQ.TEST
// (`../distributions/args.ts`).
//
// - degrees-freedom is truncated to an integer, and refused when its integer part is not definite.
//   A distribution gives #NUM! for degrees-freedom below 1 or above 10^10, and an inverse for
//   degrees-freedom below 1 or 10^10 and above, as CHIDIST and CHIINV do.
// - CHISQ.DIST gives P(X <= x) = P(k/2, x/2) when cumulative is TRUE, and the density
//   x^(k/2-1) e^(-x/2) / (2^(k/2) Γ(k/2)) when it is FALSE. It gives #NUM! for x < 0. The density
//   at x = 0 is 1/2 for k = 2, 0 for k > 2, and not finite for k = 1, so #NUM! (18.17.5.4), as
//   GAMMADIST (18.17.7.131) gives for its shape below 1.
// - CHISQ.DIST.RT is CHIDIST, and CHISQ.TEST is CHITEST, with the same refusals.
// - CHISQ.INV seeks x with P(X <= x) = probability, and CHISQ.INV.RT seeks x with P(X > x) =
//   probability. Each gives #NUM! for a probability below 0 or above 1. The distribution starts
//   at x = 0, so CHISQ.INV gives 0 for a probability of 0, and CHISQ.INV.RT gives 0 for 1. The
//   opposite probability has no finite x and is refused: no subclause states an error for the
//   dotted names. Each search matches the tail that is at most 1/2, so a small
//   probability keeps its precision.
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
import {
  degrees,
  DEGREES_LIMIT,
  logicalOf,
  numbersOf,
  refuse,
  stopOf,
} from '../distributions/args';
import { inverseGamma } from '../distributions/inverse';
import { gammaDensity, incompleteGamma } from '../distributions/special';
import { alias, callReused } from './delegate';

/**
 * The probability and the degrees of freedom of an inverse, or the value that ends it: 0 for the
 * probability `start` at x = 0.
 */
function inverseArgs(
  name: string,
  start: number,
  args: readonly FunctionArg[],
  context: FunctionContext
): readonly [number, number] | StackValue {
  const numbers = numbersOf(args, context);
  if (!Array.isArray(numbers)) return numbers;
  const [p, df] = numbers as [number, number];
  if (p < 0 || p > 1) return errorValue('#NUM!');
  const k = degrees(df);
  if (k === undefined) return refuse(name);
  if (k < 1 || k >= DEGREES_LIMIT) return errorValue('#NUM!');
  if (p === start) return numberResult(0);
  if (p === 0 || p === 1) return refuse(name);
  return [p, k];
}

/** The entries of the chi-squared calls, by folded name. */
export const CHI_SQUARED: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  [
    'CHISQ.DIST',
    eager(3, 3, ONE, (args, context) => {
      const stop = stopOf(args);
      if (stop) return stop;
      const numbers = numbersOf(args.slice(0, 2), context);
      if (!Array.isArray(numbers)) return numbers;
      const cumulative: boolean | Stop = logicalOf(args[2]!);
      if (typeof cumulative !== 'boolean') return cumulative;
      const [x, df] = numbers as [number, number];
      if (x < 0) return errorValue('#NUM!');
      const k = degrees(df);
      if (k === undefined) return refuse('CHISQ.DIST');
      if (k < 1 || k > DEGREES_LIMIT) return errorValue('#NUM!');
      if (cumulative) {
        const tails = incompleteGamma(k / 2, x / 2, context.counter);
        return tails === undefined ? refuse('CHISQ.DIST') : numberResult(tails.lower);
      }
      if (x === 0) return k === 1 ? errorValue('#NUM!') : numberResult(k === 2 ? 0.5 : 0);
      return numberResult(gammaDensity(k / 2, x / 2, context.counter) / 2);
    }),
  ],
  ['CHISQ.DIST.RT', alias('CHISQ.DIST.RT', 'CHIDIST')],
  [
    'CHISQ.INV',
    eager(2, 2, ONE, (args, context) => {
      const read = inverseArgs('CHISQ.INV', 0, args, context);
      if (!Array.isArray(read)) return read as StackValue;
      const [p, k] = read as readonly [number, number];
      const root =
        p <= 0.5
          ? inverseGamma(k / 2, p, 'lower', context.counter, 2)
          : inverseGamma(k / 2, 1 - p, 'upper', context.counter, 2);
      if (root === undefined) return refuse('CHISQ.INV');
      return root === 'not-converged' ? errorValue('#N/A') : numberResult(root);
    }),
  ],
  [
    'CHISQ.INV.RT',
    eager(2, 2, ONE, (args, context) => {
      const read = inverseArgs('CHISQ.INV.RT', 1, args, context);
      if (!Array.isArray(read)) return read as StackValue;
      const [p, k] = read as readonly [number, number];
      return callReused('CHISQ.INV.RT', 'CHIINV', [numberResult(p), numberResult(k)], context);
    }),
  ],
  ['CHISQ.TEST', alias('CHISQ.TEST', 'CHITEST')],
]);
