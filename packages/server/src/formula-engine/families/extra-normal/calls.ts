/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The scalar calls of the extra normal family (server-workbook-calculation task 4.4): NORM.DIST,
// NORM.INV, NORM.S.DIST, NORM.S.INV, LOGNORM.DIST, LOGNORM.INV, PHI, GAUSS, CONFIDENCE.NORM and
// CONFIDENCE.T. None has a subclause in ECMA-376 Part 1, 18.17.7. Each call follows the formula
// of the nearest subclause, which the file comments name, and every input that no rule settles is
// refused.
//
// - Arguments (shared with the distributions family, `distributions/args.ts`): each parameter
//   takes one value (18.17.2.4); an unsupported argument stops the call first, then the leftmost
//   error, then the conversions from left to right by design D3. A cumulative argument is a
//   logical value by D3: a number is TRUE when it is not 0, and text is `text-conversion`. No
//   parameter takes an empty argument: such a call is not calculated.
// - Domain errors: the subclauses of the compatibility names state #NUM! for a standard deviation
//   of 0 or less, a probability outside (0, 1), an x of 0 or less for the lognormal, an alpha
//   outside (0, 1) and a size below 1 (18.17.7.47, 18.17.7.200, 18.17.7.201, 18.17.7.229,
//   18.17.7.230 and 18.17.7.232). No subclause states an error for these names, so each such
//   input is refused, never given a guessed error.
// - A result that is not finite is #NUM! (18.17.5.4; `numberResult`), such as a density over a
//   very small standard deviation or an inverse whose value passes the double range. A kernel
//   that does not settle is refused (`kernels.ts`).
// - The formulas:
//   - NORM.DIST(x, μ, σ, cumulative) is NORMDIST (18.17.7.229); NORM.INV(p, μ, σ) is NORMINV
//     (18.17.7.230); NORM.S.INV(p) is NORMSINV (18.17.7.232).
//   - NORM.S.DIST(z, cumulative) is NORMSDIST(z) (18.17.7.231) when cumulative, else the density
//     of 18.17.7.231. PHI(z) is that density. GAUSS(z) is NORMSDIST(z) - 1/2, computed without the
//     subtraction (`kernels.ts`).
//   - LOGNORM.DIST(x, μ, σ, cumulative) is LOGNORMDIST (18.17.7.201) when cumulative, else the
//     density of ln x, φ((ln x - μ) / σ) / (x σ). LOGNORM.INV(p, μ, σ) is LOGINV (18.17.7.200).
//   - CONFIDENCE.NORM(alpha, σ, size) is CONFIDENCE (18.17.7.47, `normal/calls.ts`): z × σ / √n
//   with
//     P(|Z| > z) = alpha and n the size truncated to an integer. A size whose integer part is not
//     definite is refused (`integer-part.ts`).
//   - CONFIDENCE.T(alpha, σ, size) is TINV(alpha, n - 1) × σ / √n (18.17.7.325), with n the size
//     truncated. n = 1 has no degrees of freedom and is refused. More than `STUDENT_DEGREES`
//     degrees of freedom are refused: above it, the shared incomplete beta loses relative
//     precision (the tests measure 2×10^-12 at most up to the bound, and 10^-7 at 10^10), so
//     a value there would be an approximation.
import { numberResult } from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import { eager, ONE, type FunctionContext, type FunctionEntry } from '../../functions/table';
import { logicalOf, numbersOf, refuse, stopOf } from '../distributions/args';
import { integerPart } from '../integer-part';
import {
  gauss,
  inverseNormal,
  lognormalDensity,
  lowerTail,
  normalDensity,
  REFUSED,
  studentQuantile,
  twoTailedNormal,
  type Kernel,
} from './kernels';

/** A result from a kernel: a number by `numberResult`, or the refusal of `name`. */
const result = (name: string, value: Kernel): StackValue =>
  value === REFUSED ? refuse(name) : numberResult(value);

/** The most degrees of freedom of CONFIDENCE.T: the range where the tests verify its precision. */
export const STUDENT_DEGREES = 1_000_000;

/** Whether p is a probability strictly between 0 and 1. */
const open = (p: number) => p > 0 && p < 1;

/** An entry of `count` number parameters, each of one value, with no empty argument. */
function numeric(
  name: string,
  count: number,
  compute: (x: readonly number[], context: FunctionContext) => Kernel | StackValue
): FunctionEntry {
  return eager(count, count, ONE, (args, context) => {
    const x = numbersOf(args, context);
    if (!Array.isArray(x)) return x;
    const out = compute(x as number[], context);
    return typeof out === 'object' ? out : result(name, out);
  });
}

/**
 * An entry of `count - 1` number parameters and a last cumulative parameter. Every argument is
 * checked for a stop first, then converted from left to right.
 */
function withFlag(
  name: string,
  count: number,
  compute: (
    x: readonly number[],
    cumulative: boolean,
    context: FunctionContext
  ) => Kernel | StackValue
): FunctionEntry {
  return eager(count, count, ONE, (args, context) => {
    // Stops over every argument first, the flag included, then the conversions left to right.
    const stop = stopOf(args);
    if (stop) return stop;
    const x = numbersOf(args.slice(0, count - 1), context);
    if (!Array.isArray(x)) return x;
    const cumulative = logicalOf(args[count - 1]!);
    if (typeof cumulative !== 'boolean') return cumulative;
    const out = compute(x as number[], cumulative, context);
    return typeof out === 'object' ? out : result(name, out);
  });
}

const NORM_DIST = withFlag('NORM.DIST', 4, ([x, mean, sd], cumulative, { counter }) => {
  if (!(sd! > 0)) return refuse('NORM.DIST');
  return cumulative ? lowerTail((x! - mean!) / sd!, counter) : normalDensity(x!, mean!, sd!);
});

const NORM_INV = numeric('NORM.INV', 3, ([p, mean, sd], { counter }) => {
  if (!open(p!) || !(sd! > 0)) return refuse('NORM.INV');
  const z = inverseNormal(p!, counter);
  return z === REFUSED ? z : mean! + sd! * z;
});

const NORM_S_DIST = withFlag('NORM.S.DIST', 2, ([z], cumulative, { counter }) =>
  cumulative ? lowerTail(z!, counter) : normalDensity(z!, 0, 1)
);

const NORM_S_INV = numeric('NORM.S.INV', 1, ([p], { counter }) =>
  open(p!) ? inverseNormal(p!, counter) : refuse('NORM.S.INV')
);

const LOGNORM_DIST = withFlag('LOGNORM.DIST', 4, ([x, mean, sd], cumulative, { counter }) => {
  if (!(x! > 0) || !(sd! > 0)) return refuse('LOGNORM.DIST');
  return cumulative
    ? lowerTail((Math.log(x!) - mean!) / sd!, counter)
    : lognormalDensity(x!, mean!, sd!);
});

const LOGNORM_INV = numeric('LOGNORM.INV', 3, ([p, mean, sd], { counter }) => {
  if (!open(p!) || !(sd! > 0)) return refuse('LOGNORM.INV');
  const z = inverseNormal(p!, counter);
  return z === REFUSED ? z : Math.exp(mean! + sd! * z);
});

const PHI = numeric('PHI', 1, ([z]) => normalDensity(z!, 0, 1));

const GAUSS = numeric('GAUSS', 1, ([z], { counter }) => gauss(z!, counter));

const CONFIDENCE_NORM = numeric('CONFIDENCE.NORM', 3, ([alpha, sd, size], { counter }) => {
  const n = integerPart(size!);
  if (!open(alpha!) || !(sd! > 0) || n === undefined || n < 1) return refuse('CONFIDENCE.NORM');
  const z = twoTailedNormal(alpha!, counter);
  return z === REFUSED ? z : (z * sd!) / Math.sqrt(n);
});

const CONFIDENCE_T = numeric('CONFIDENCE.T', 3, ([alpha, sd, size], { counter }) => {
  const n = integerPart(size!) ?? 0;
  const k = n - 1;
  if (!open(alpha!) || !(sd! > 0) || !(k >= 1 && k <= STUDENT_DEGREES))
    return refuse('CONFIDENCE.T');
  const t = studentQuantile(k, alpha!, counter);
  return t === REFUSED ? t : (t * sd!) / Math.sqrt(n);
});

/** The scalar entries, by folded name. */
export const SCALAR_ENTRIES: readonly (readonly [string, FunctionEntry])[] = [
  ['CONFIDENCE.NORM', CONFIDENCE_NORM],
  ['CONFIDENCE.T', CONFIDENCE_T],
  ['GAUSS', GAUSS],
  ['LOGNORM.DIST', LOGNORM_DIST],
  ['LOGNORM.INV', LOGNORM_INV],
  ['NORM.DIST', NORM_DIST],
  ['NORM.INV', NORM_INV],
  ['NORM.S.DIST', NORM_S_DIST],
  ['NORM.S.INV', NORM_S_INV],
  ['PHI', PHI],
];
