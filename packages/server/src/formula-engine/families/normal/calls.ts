/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The scalar calls of the normal family (server-workbook-calculation task 4.4): NORMDIST
// (ECMA-376 Part 1, 18.17.7.229), NORMSDIST (18.17.7.231), NORMINV (18.17.7.230), NORMSINV
// (18.17.7.232), LOGNORMDIST (18.17.7.201), LOGINV (18.17.7.200) and CONFIDENCE (18.17.7.47).
//
// - Each parameter takes one value (18.17.2.4). Arguments stop the call as an operator's operands
//   do (design D3 of `workbook-formulas`): an unsupported argument first, then the leftmost error,
//   then the conversions from left to right. A number argument converts by D3: an empty value is
//   0, a logical value is 1 or 0, and text of ASCII digits is its number. The cumulative-flag of
//   NORMDIST is a logical value (18.17.7.229) and converts by D3: an empty value is FALSE, a
//   number is TRUE when it is not 0, and text is `text-conversion`.
// - Each domain error that a subclause states is #NUM!, as it states: a standard deviation of 0
//   or less, a probability of 0 or less or of 1 or more, an x of 0 or less for LOGNORMDIST, an
//   alpha outside (0, 1) and a size below 1 for CONFIDENCE.
// - LOGNORMDIST is NORMSDIST((ln x - mean) / standard-dev) and LOGINV is
//   e^(mean + standard-dev × NORMSINV(p)), as their formulas state.
// - CONFIDENCE truncates size to an integer (18.17.7.47); a size whose integer part is not definite
//   is not calculated (`integer-part.ts`). 18.17.7.47 gives no formula. For a normal mean, the
//   interval mean ± z × standard-dev / √size has the confidence level 1 - alpha when
//   P(|Z| > z) = alpha, so z is the inverse of 18.17.7.232 at alpha/2 with the opposite sign. Both
//   examples of 18.17.7.47 agree with it to their 10 digits. 1 - alpha/2 is never formed: it is 1
//   for an alpha of 1E-17.
// - A result that is not finite is #NUM! (18.17.5.4; `numberResult`), such as a density over a
//   standard deviation near 0. An inverse whose Newton steps do not settle is #N/A (18.17.7.230,
//   18.17.7.232); the bounds of `distribution.ts` make every loop settle, so this is a guard.
import { errorValue, numberResult, toLogical, unsupported } from '../../../formula/formula-values';
import type { RunCounter } from '../../engine-limits';
import type { StackValue } from '../../evaluate';
import { eager, numberArg, ONE, type FunctionArg, type FunctionEntry } from '../../functions/table';
import { integerPart } from '../integer-part';
import { firstStop, type Arg } from './args';
import { density, normalInverse, normalLower, normalTwoTailed, NotConverged } from './distribution';

/** The numbers of the arguments by design D3, or the value that stops the call. */
function numbersOf(args: readonly Arg[], counter: RunCounter): number[] | StackValue {
  const out: number[] = [];
  for (const arg of args) {
    const n = numberArg(arg, counter);
    if (typeof n !== 'number') return n;
    out.push(n);
  }
  return out;
}

/** #NUM!, the stated domain error of each subclause of this family. */
const domain = () => errorValue('#NUM!');

/** The value of an inverse, or #N/A when its Newton steps do not settle. */
function inverse(
  p: number,
  counter: RunCounter,
  solve: typeof normalInverse = normalInverse
): number | StackValue {
  try {
    return solve(p, counter);
  } catch (error) {
    if (error instanceof NotConverged) return errorValue('#N/A');
    throw error;
  }
}

/**
 * The value of a lower tail. 18.17.7.231 states no error for a value that cannot be computed, so
 * a loop that does not settle is not calculated. The bounds of `distribution.ts` make it settle.
 */
function lower(z: number, counter: RunCounter, name: string): number | StackValue {
  try {
    return normalLower(z, counter);
  } catch (error) {
    if (error instanceof NotConverged) return unsupported('function-not-calculated', name);
    throw error;
  }
}

/**
 * An entry of `count` number parameters, each of one value: the arguments stop it as operands
 * do, then convert in order, then `compute` takes their numbers.
 */
function numeric(
  count: number,
  compute: (x: readonly number[], counter: RunCounter) => StackValue | number
): FunctionEntry {
  return eager(count, count, ONE, (args: readonly FunctionArg[], context) => {
    const values = args as readonly Arg[];
    const stop = firstStop(values);
    if (stop) return stop;
    const x = numbersOf(values, context.counter);
    if (!Array.isArray(x)) return x;
    const result = compute(x, context.counter);
    return typeof result === 'number' ? numberResult(result) : result;
  });
}

const NORMSDIST = numeric(1, ([z], counter) => lower(z!, counter, 'NORMSDIST'));

const NORMSINV = numeric(1, ([p], counter) => (p! > 0 && p! < 1 ? inverse(p!, counter) : domain()));

const NORMINV = numeric(3, ([p, mean, sd], counter) => {
  if (!(p! > 0 && p! < 1) || !(sd! > 0)) return domain();
  const z = inverse(p!, counter);
  return typeof z === 'number' ? mean! + sd! * z : z;
});

const LOGNORMDIST = numeric(3, ([x, mean, sd], counter) => {
  if (!(x! > 0) || !(sd! > 0)) return domain();
  return lower((Math.log(x!) - mean!) / sd!, counter, 'LOGNORMDIST');
});

const LOGINV = numeric(3, ([p, mean, sd], counter) => {
  if (!(p! > 0 && p! < 1) || !(sd! > 0)) return domain();
  const z = inverse(p!, counter);
  return typeof z === 'number' ? Math.exp(mean! + sd! * z) : z;
});

const CONFIDENCE = numeric(3, ([alpha, sd, size], counter) => {
  if (!(alpha! > 0 && alpha! < 1) || !(sd! > 0)) return domain();
  const n = integerPart(size!);
  if (n === undefined) return unsupported('function-not-calculated', 'CONFIDENCE');
  if (n < 1) return domain();
  const z = inverse(alpha!, counter, normalTwoTailed);
  return typeof z === 'number' ? (z * sd!) / Math.sqrt(n) : z;
});

/** NORMDIST: x, mean, standard-deviation, then the logical cumulative-flag. */
const NORMDIST = eager(4, 4, ONE, (args, context) => {
  const values = args as readonly Arg[];
  const stop = firstStop(values);
  if (stop) return stop;
  const x = numbersOf(values.slice(0, 3), context.counter);
  if (!Array.isArray(x)) return x;
  const flag = values[3]!;
  if (flag.kind === 'unsupported') return flag;
  const cumulative = toLogical(flag);
  if (typeof cumulative !== 'boolean') return cumulative;
  const [at, mean, sd] = x as [number, number, number];
  if (!(sd > 0)) return domain();
  const z = (at - mean) / sd;
  if (!cumulative) return numberResult(density(z) / sd);
  const p = lower(z, context.counter, 'NORMDIST');
  return typeof p === 'number' ? numberResult(p) : p;
});

/** The scalar entries, by folded name. */
export const SCALAR_ENTRIES: readonly (readonly [string, FunctionEntry])[] = [
  ['CONFIDENCE', CONFIDENCE],
  ['LOGINV', LOGINV],
  ['LOGNORMDIST', LOGNORMDIST],
  ['NORMDIST', NORMDIST],
  ['NORMINV', NORMINV],
  ['NORMSDIST', NORMSDIST],
  ['NORMSINV', NORMSINV],
];
