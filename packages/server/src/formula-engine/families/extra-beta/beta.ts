/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// BETA.DIST and BETA.INV of the extra beta family. Neither name has a subclause of ECMA-376
// Part 1. Their parameters, ranges and errors follow BETADIST (18.17.7.27) and BETAINV
// (18.17.7.28), with these differences:
//
// BETA.DIST(x, alpha, beta, cumulative, [A], [B]):
// - `cumulative` converts as a logical value (design D3). TRUE gives I_z(alpha, beta) with
//   z = (x - A) / (B - A), the shared regularized incomplete beta function. FALSE gives the
//   density z^(alpha-1) (1-z)^(beta-1) / (B(alpha, beta) (B - A)).
// - A is 0 and B is 1 when omitted. An empty A is 0, as the example of 18.17.7.27 gives it. An
//   empty B has two readings and no evidence decides them: refused, as for BETADIST.
// - #NUM! for alpha <= 0 or beta <= 0, and for x < A, x > B or A = B.
// - The density at an end of the interval is its limit: at z = 0 it is 0 for alpha > 1,
//   beta / (B - A) for alpha = 1, and not finite for alpha < 1, so #NUM! (18.17.5.4); the same
//   at z = 1 with the roles of alpha and beta exchanged.
//
// BETA.INV(probability, alpha, beta, [A], [B]) seeks z with I_z(alpha, beta) = probability and
// gives A + (B - A) z:
// - #NUM! for alpha <= 0, beta <= 0, a probability of 0 or less or of 1 or more, and A >= B.
// - A search that does not converge is refused: BETAINV gives #N/A, but no evidence states the
//   result of the dotted name. The search matches the tail that is at most 1/2.
//
// A kernel that does not converge in its bound is refused (`distributions/special.ts`).
import { errorValue, numberResult, type Stop } from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import { eager, ONE, type FunctionEntry } from '../../functions/table';
import { logicalOf, numbersOf, refuse, stopOf } from '../distributions/args';
import { inverseBeta } from '../distributions/inverse';
import { betaDensity, incompleteBeta } from '../distributions/special';

const NUM = errorValue('#NUM!');

/** The density of the standard beta distribution at an end: z = 0 when `low`, else z = 1. */
function endDensity(alpha: number, beta: number, low: boolean): number {
  const near = low ? alpha : beta;
  const far = low ? beta : alpha;
  if (near < 1) return Infinity;
  // With near = 1, the density is (1 - z)^(far - 1) / B(1, far) = far at the end.
  return near === 1 ? far : 0;
}

const betaDist: FunctionEntry = {
  ...eager(4, 6, ONE, (args, context): StackValue => {
    const stop = stopOf(args);
    if (stop) return stop;
    if (args[5] === null && args.length > 5) return refuse('BETA.DIST');
    const numbers = numbersOf([args[0]!, args[1]!, args[2]!, ...args.slice(4)], context);
    if (!Array.isArray(numbers)) return numbers;
    const cumulative: boolean | Stop = logicalOf(args[3]!);
    if (typeof cumulative !== 'boolean') return cumulative;
    const [x, alpha, beta, low = 0, high = 1] = numbers as (number | undefined)[];
    if (alpha! <= 0 || beta! <= 0) return NUM;
    if (x! < low || x! > high || low === high) return NUM;
    const width = high - low;
    const z = (x! - low) / width;
    const y = (high - x!) / width;
    if (cumulative) {
      const tails = incompleteBeta(alpha!, beta!, z, y, context.counter);
      return tails === undefined ? refuse('BETA.DIST') : numberResult(tails.lower);
    }
    if (z === 0 || y === 0) return numberResult(endDensity(alpha!, beta!, z === 0) / width);
    context.counter.step();
    return numberResult(betaDensity(alpha!, beta!, z, y, context.counter) / width);
  }),
  empty: 4,
};

const betaInv: FunctionEntry = {
  ...eager(3, 5, ONE, (args, context): StackValue => {
    const numbers = numbersOf(args, context);
    if (!Array.isArray(numbers)) return numbers;
    if (args[4] === null && args.length > 4) return refuse('BETA.INV');
    const [p, alpha, beta, low = 0, high = 1] = numbers as (number | undefined)[];
    if (alpha! <= 0 || beta! <= 0 || p! <= 0 || p! >= 1 || low >= high) return NUM;
    const root =
      p! <= 0.5
        ? inverseBeta(alpha!, beta!, p!, context.counter)
        : inverseBeta(beta!, alpha!, 1 - p!, context.counter);
    if (root === undefined || root === 'not-converged') return refuse('BETA.INV');
    const z = p! <= 0.5 ? root[0] : root[1];
    return numberResult(low + (high - low) * z);
  }),
  empty: 3,
};

/** The entries of BETA.DIST and BETA.INV, by folded name. */
export function betaEntries(): [string, FunctionEntry][] {
  return [
    ['BETA.DIST', betaDist],
    ['BETA.INV', betaInv],
  ];
}
