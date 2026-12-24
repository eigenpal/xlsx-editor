/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The gamma and chi-squared calls of the distributions family (server-workbook-calculation task
// 4.4): GAMMALN (ECMA-376 Part 1, 18.17.7.133), GAMMADIST (18.17.7.131), GAMMAINV (18.17.7.132),
// CHIDIST (18.17.7.36) and CHIINV (18.17.7.37). Each parameter takes one value (`args.ts`).
//
// - GAMMALN is ln Γ(x), and #NUM! for x <= 0. An integer x up to 171 takes the exact factorial
//   (x - 1)!, so GAMMALN(1) and GAMMALN(2) are 0.
// - GAMMADIST gives P(alpha, x/beta) when cumulative-flag is TRUE, and the density
//   x^(alpha-1) e^(-x/beta) / (beta^alpha Γ(alpha)) when it is FALSE. It gives #NUM! for x < 0,
//   alpha <= 0 or beta <= 0. The flag converts as a logical value (design D3), so a text flag is
//   `text-conversion`. The density at x = 0 is 0 for alpha > 1, 1/beta for alpha = 1, and not
//   finite, so #NUM! (18.17.5.4), for alpha < 1.
// - GAMMAINV seeks x with GAMMADIST(x, alpha, beta, TRUE) = probability. It gives #NUM! for a
//   probability below 0 or above 1, and for alpha <= 0 or beta <= 0. A probability of 0 gives 0.
//   A probability of 1 has no finite x: 18.17.7.132 gives #N/A when a value cannot be computed.
// - CHIDIST is P(X > x) for a chi-squared X: Q(df/2, x/2). degrees-freedom is truncated to an
//   integer. It gives #NUM! for x < 0, and for degrees-freedom below 1 or above 10^10.
// - CHIINV seeks x with CHIDIST(x, df) = probability. It gives #NUM! for a probability below 0 or
//   above 1, and for degrees-freedom below 1 or 10^10 and above. A probability of 1 gives 0, and a
//   probability of 0 has no finite x: #N/A, as for GAMMAINV.
// - An inverse that does not converge gives #N/A. A distribution whose expansion does not
//   converge in its bound is refused (`special.ts`): its subclause gives no error for that case.
// - A search matches the tail that is at most 1/2, so a small probability keeps its precision.
import { errorValue, numberResult, type Stop } from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import { eager, ONE, type FunctionContext, type FunctionEntry } from '../../functions/table';
import { degrees, DEGREES_LIMIT, logicalOf, numbersOf, refuse, stopOf } from './args';
import { inverseGamma, type Search, type Tail } from './inverse';
import { gammaDensity, incompleteGamma, lnGamma } from './special';

/** An entry whose arguments are all numbers. */
const numeric = (
  min: number,
  max: number,
  compute: (numbers: readonly number[], context: FunctionContext) => StackValue
): FunctionEntry =>
  eager(min, max, ONE, (args, context) => {
    const numbers = numbersOf(args, context);
    return Array.isArray(numbers) ? compute(numbers as number[], context) : numbers;
  });

/** ln((n - 1)!) for an integer n from 1 to 171, from the exact product. */
function lnFactorial(n: number, context: FunctionContext): number {
  context.counter.step(n);
  let product = 1n;
  for (let i = 2; i < n; i += 1) product *= BigInt(i);
  return Math.log(Number(product));
}

/** The value of a search: the point, #N/A when it did not converge, or refused. */
function searched(name: string, root: Search): StackValue {
  if (root === undefined) return refuse(name);
  return root === 'not-converged' ? errorValue('#N/A') : numberResult(root);
}

/**
 * The x of the gamma distribution of shape a and the scale at the lower probability p, for
 * 0 < p < 1: the search matches the tail that is at most 1/2.
 */
function gammaQuantile(
  a: number,
  lower: number,
  upper: number,
  scale: number,
  context: FunctionContext
): Search {
  const [target, tail]: [number, Tail] = lower <= 0.5 ? [lower, 'lower'] : [upper, 'upper'];
  return inverseGamma(a, target, tail, context.counter, scale);
}

/** The entries of the gamma and chi-squared calls, by folded name. */
export const GAMMA: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  [
    'GAMMALN',
    numeric(1, 1, ([x], context) => {
      if (x! <= 0) return errorValue('#NUM!');
      if (Number.isInteger(x) && x! <= 171) return numberResult(lnFactorial(x!, context));
      return numberResult(lnGamma(x!));
    }),
  ],
  [
    'GAMMADIST',
    eager(4, 4, ONE, (args, context) => {
      const stop = stopOf(args);
      if (stop) return stop;
      const numbers = numbersOf(args.slice(0, 3), context);
      if (!Array.isArray(numbers)) return numbers;
      const cumulative: boolean | Stop = logicalOf(args[3]!);
      if (typeof cumulative !== 'boolean') return cumulative;
      const [x, alpha, beta] = numbers as [number, number, number];
      if (x < 0 || alpha <= 0 || beta <= 0) return errorValue('#NUM!');
      const y = x / beta;
      if (cumulative) {
        const tails = incompleteGamma(alpha, y, context.counter);
        return tails === undefined ? refuse('GAMMADIST') : numberResult(tails.lower);
      }
      // e^-y is 0 long before y passes the double range, unless alpha is as large as y.
      if (y === Infinity && alpha < 1e300) return numberResult(0);
      if (y === 0)
        return alpha > 1 ? numberResult(0) : numberResult(alpha === 1 ? 1 / beta : Infinity);
      return numberResult(gammaDensity(alpha, y, context.counter) / beta);
    }),
  ],
  [
    'GAMMAINV',
    numeric(3, 3, ([p, alpha, beta], context) => {
      if (p! < 0 || p! > 1 || alpha! <= 0 || beta! <= 0) return errorValue('#NUM!');
      if (p === 0) return numberResult(0);
      if (p === 1) return errorValue('#N/A');
      return searched('GAMMAINV', gammaQuantile(alpha!, p!, 1 - p!, beta!, context));
    }),
  ],
  [
    'CHIDIST',
    numeric(2, 2, ([x, df], context) => {
      if (x! < 0) return errorValue('#NUM!');
      const k = degrees(df!);
      if (k === undefined) return refuse('CHIDIST');
      if (k < 1 || k > DEGREES_LIMIT) return errorValue('#NUM!');
      const tails = incompleteGamma(k / 2, x! / 2, context.counter);
      return tails === undefined ? refuse('CHIDIST') : numberResult(tails.upper);
    }),
  ],
  [
    'CHIINV',
    numeric(2, 2, ([p, df], context) => {
      if (p! < 0 || p! > 1) return errorValue('#NUM!');
      const k = degrees(df!);
      if (k === undefined) return refuse('CHIINV');
      if (k < 1 || k >= DEGREES_LIMIT) return errorValue('#NUM!');
      if (p === 1) return numberResult(0);
      if (p === 0) return errorValue('#N/A');
      // CHIDIST is the upper probability: the lower one is 1 - p.
      return searched('CHIINV', gammaQuantile(k / 2, 1 - p!, p!, 2, context));
    }),
  ],
]);
