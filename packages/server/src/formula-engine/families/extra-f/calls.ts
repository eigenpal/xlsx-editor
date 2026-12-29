/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The calculations of the extra F family (server task 4.4), by the signatures of `profile.ts`.
// They reuse the kernels and the argument reads of the distributions family.
//
// - Arguments. Each parameter of F.DIST, F.DIST.RT, F.INV and F.INV.RT takes one value
//   (`numbersOf`, `logicalOf`): an unsupported argument stops the call first, then the leftmost
//   error, then the arguments convert left to right (design D3). Both degrees of freedom are
//   truncated to integers, and each must be in [1, 10^10), as FDIST and FINV state (ECMA-376
//   Part 1, 18.17.7.118, 18.17.7.121).
// - The F distribution of m and n degrees of freedom at x >= 0, with r = (m / n) x and
//   w = 1 / (1 + r): the upper tail is I_w(n/2, m/2) and the lower tail I_(1-w)(m/2, n/2), both
//   from one incomplete beta call with w and 1 - w at full precision (`split`). A ratio past the
//   double range gives ln w to the kernel, as FDIST does.
// - The density is z^(m/2) (1 - z)^(n/2) / (x B(m/2, n/2)) with z = r / (1 + r). At
//   x = 0 it is 1 for m = 2 and 0 for m > 2; for m = 1 it has no finite value (gap `pole`).
// - The inverses search the beta variable that is at most about 1/2 (`inverseBeta`), and compute
//   x from it, so a small probability keeps its precision. A search that does not converge in its
//   bound gives #N/A, as 18.17.7.121 states for a value that cannot be computed.
// - F.TEST reads its two arrays as FTEST does (18.17.7.128): numbers count, and text, logical
//   values and empty cells are skipped. Charge each square separately.
import { Moments } from '../reductions/binary';
import { varianceProbability } from '../distributions/samples';
import { errorValue, numberResult, type Stop } from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import type { FunctionArg, FunctionContext } from '../../functions/table';
import { degrees, DEGREES_LIMIT, logicalOf, numbersOf, stopOf } from '../distributions/args';
import { inverseBeta } from '../distributions/inverse';
import { betaLogFront, incompleteBeta, lnBeta, split, type Tails } from '../distributions/special';
import type { ExtraFGap } from './profile';

/** A value, or a call that the profile accepts but that is not calculated, with its gap. */
export type Outcome = StackValue | { readonly kind: 'open'; readonly gap: ExtraFGap };

const open = (gap: ExtraFGap): Outcome => ({ kind: 'open', gap });

/** A finite number as a result, else the gap `kernel`. */
const finite = (value: number): Outcome =>
  Number.isFinite(value) ? numberResult(value) : open('kernel');

/**
 * Degrees of freedom after truncation; #NUM! outside [1, 10^10), and the gap `count` for a
 * number whose integer part is not definite.
 */
function degreesOf(df1: number, df2: number): readonly [number, number] | Outcome {
  const m = degrees(df1);
  const n = degrees(df2);
  if (m === undefined || n === undefined) return open('count');
  const valid = (k: number) => k >= 1 && k < DEGREES_LIMIT;
  return valid(m) && valid(n) ? [m, n] : errorValue('#NUM!');
}

/** The lower and upper tails of the F distribution of m and n degrees of freedom at x >= 0. */
function fTails(x: number, m: number, n: number, context: FunctionContext): Tails | undefined {
  const ratio = (m / n) * x;
  // I_w(n/2, m/2) with w = 1 / (1 + r): its lower tail is the upper tail of F.
  const beta = Number.isFinite(ratio)
    ? incompleteBeta(n / 2, m / 2, ...split(ratio), context.counter)
    : incompleteBeta(n / 2, m / 2, n / m / x, 1, context.counter, Math.log(n / m) - Math.log(x));
  return beta && { lower: beta.upper, upper: beta.lower };
}

/** The density of the F distribution of m and n degrees of freedom at x >= 0. */
function fDensity(x: number, m: number, n: number, context: FunctionContext): Outcome {
  if (x === 0) return m === 1 ? open('pole') : numberResult(m === 2 ? 1 : 0);
  const ratio = (m / n) * x;
  if (Number.isFinite(ratio) && ratio > 0) {
    const [y, z] = split(ratio);
    return finite(Math.exp(betaLogFront(m / 2, n / 2, z, y, context.counter) - Math.log(x)));
  }
  const lnRatio = Math.log(m / n) + Math.log(x);
  const ln1pRatio = ratio > 0 ? lnRatio : 0;
  const ln =
    Math.log(m / n) + (m / 2 - 1) * lnRatio - ((m + n) / 2) * ln1pRatio - lnBeta(m / 2, n / 2);
  return finite(Math.exp(ln));
}

/** The numbers of the leading one-value arguments, after the stop of the whole call. */
function leading(
  args: readonly FunctionArg[],
  count: number,
  context: FunctionContext
): number[] | Stop {
  const stop = stopOf(args);
  if (stop) return stop;
  const numbers = numbersOf(args.slice(0, count), context);
  return Array.isArray(numbers) ? (numbers as number[]) : numbers;
}

/** F.DIST(x, df1, df2, cumulative): the lower tail, or the density. */
export function fDist(args: readonly FunctionArg[], context: FunctionContext): Outcome {
  const numbers = leading(args, 3, context);
  if (!Array.isArray(numbers)) return numbers;
  const cumulative = logicalOf(args[3]!);
  if (typeof cumulative !== 'boolean') return cumulative;
  const [x, df1, df2] = numbers as [number, number, number];
  if (x < 0) return errorValue('#NUM!');
  const df = degreesOf(df1, df2);
  if ('kind' in df) return df;
  if (!cumulative) return fDensity(x, ...df, context);
  const tails = fTails(x, ...df, context);
  return tails ? finite(tails.lower) : open('kernel');
}

/** F.DIST.RT(x, df1, df2): the upper tail, FDIST. */
export function fDistRt(args: readonly FunctionArg[], context: FunctionContext): Outcome {
  const numbers = leading(args, 3, context);
  if (!Array.isArray(numbers)) return numbers;
  const [x, df1, df2] = numbers as [number, number, number];
  if (x < 0) return errorValue('#NUM!');
  const df = degreesOf(df1, df2);
  if ('kind' in df) return df;
  const tails = fTails(x, ...df, context);
  return tails ? finite(tails.upper) : open('kernel');
}

/**
 * The x with a lower tail of `lower` and an upper tail of `upper` = 1 - `lower`, both given at
 * full precision, for 0 < lower < 1. The lower tail is I_z(m/2, n/2) with z = r / (1 + r), and
 * x = (n / m) z / (1 - z).
 */
function fQuantile(
  lower: number,
  upper: number,
  m: number,
  n: number,
  context: FunctionContext
): Outcome {
  const root =
    lower <= 0.5
      ? inverseBeta(m / 2, n / 2, lower, context.counter)
      : inverseBeta(n / 2, m / 2, upper, context.counter);
  if (root === undefined) return open('kernel');
  if (root === 'not-converged') return errorValue('#N/A');
  const [z, rest] = lower <= 0.5 ? root : [root[1], root[0]];
  if (rest === 0) return errorValue('#N/A');
  return finite((n * z) / (m * rest));
}

/** F.INV(probability, df1, df2) and F.INV.RT: the x with that lower, or upper, tail. */
export function fInv(
  args: readonly FunctionArg[],
  context: FunctionContext,
  tail: 'lower' | 'upper'
): Outcome {
  const numbers = leading(args, 3, context);
  if (!Array.isArray(numbers)) return numbers;
  const [p, df1, df2] = numbers as [number, number, number];
  if (p < 0 || p > 1) return errorValue('#NUM!');
  const df = degreesOf(df1, df2);
  if ('kind' in df) return df;
  // FINV gives 0 for a probability of 1 and #N/A for 0, which has no finite x (18.17.7.121).
  const lower = tail === 'lower' ? p : 1 - p;
  const upper = tail === 'lower' ? 1 - p : p;
  if (lower === 0) return numberResult(0);
  if (upper === 0) return errorValue('#N/A');
  return fQuantile(lower, upper, ...df, context);
}

/** The moments of one array argument, or the value that stops the call. */
function momentsOf(arg: FunctionArg, context: FunctionContext): Moments | Outcome {
  // A number written as the argument, or a reference of several areas: unspecified.
  if (arg === null || (arg.kind !== 'array' && arg.kind !== 'reference'))
    return open('unspecified');
  if (arg.kind === 'reference' && arg.areas.length !== 1) return open('unspecified');
  const moments = new Moments();
  let stop: Stop | undefined;
  const unsupported = context.values(arg, (value) => {
    if (value.kind === 'number') {
      context.counter.step();
      moments.add(value.value, true);
    } else if (value.kind === 'error') stop = value;
    return stop === undefined;
  });
  return unsupported ?? stop ?? moments;
}

/** F.TEST(array1, array2): twice the smaller F tail of the ratio of the sample variances. */
export function fTest(args: readonly FunctionArg[], context: FunctionContext): Outcome {
  const stop = stopOf(args);
  if (stop) return stop;
  const one = momentsOf(args[0]!, context);
  if (!(one instanceof Moments)) return one;
  const two = momentsOf(args[1]!, context);
  if (!(two instanceof Moments)) return two;
  const result = varianceProbability(one, two, context);
  return typeof result === 'number' ? finite(result) : open(result);
}
