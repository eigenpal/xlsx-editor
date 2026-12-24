/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// DELTA (18.17.7.88), GESTEP (18.17.7.136), ERF (18.17.7.108) and ERFC (18.17.7.109) of
// ECMA-376 Part 1, and the error function of the extension names ERF.PRECISE and ERFC.PRECISE.
//
// erf(z) = (2/sqrt(pi)) * integral from 0 to z of e^(-t^2) dt, and erfc(z) = 1 - erf(z). The
// subclauses state these integrals and no method or accuracy. This file uses two methods, each
// where it is stable, with a fixed bound on its terms:
//
// - For |z| below 2.5: the series e^(-z^2) * sum of 2^n z^(2n+1) / (1*3*...*(2n+1)), times
//   2/sqrt(pi). Each term is positive, so the sum has no cancellation.
// - For z of 0.5 or more: erfc(z) by the continued fraction, evaluated backward
//   erfc(z) = (e^(-z^2)/sqrt(pi)) * 2z / (2z^2+1 - 1*2/(2z^2+5 - 3*4/(2z^2+9 - ...))).
//   This keeps the relative accuracy of erfc where 1 - erf(z) would cancel.
//
// e^(-z^2) splits z^2 into a high and a low part, so the rounding of z^2 does not grow by z^2.
import { errorValue, numberResult, type CalculatedValue } from '../../../formula/formula-values';
import type { RunCounter } from '../../engine-limits';
import { eager, ONE, type FunctionEntry } from '../../functions/table';
import { firstStopOf, numberOf } from './engineering-args';

/** 2/sqrt(pi) and 1/sqrt(pi), as the nearest doubles. */
const TWO_OVER_ROOT_PI = 1.1283791670955126;
const ONE_OVER_ROOT_PI = 0.5641895835477563;

/** The most terms of the series. For |x| below 2.5 it converges in fewer than 60 terms. */
const MAX_TERMS = 200;

/** e^(-x^2), with x^2 split exactly into a high and a low part (Dekker's product). */
export function expNegSquare(x: number): number {
  const hi = x * x;
  if (hi > 746) return 0;
  // Split x into two halves of 26 bits, so each partial product is exact.
  const c = 134217729 * x; // 2^27 + 1
  const xh = c - (c - x);
  const xl = x - xh;
  const lo = xh * xh - hi + 2 * xh * xl + xl * xl;
  return Math.exp(-hi) * (1 - lo);
}

/** erf(x) for 0 <= x < 2.5, by the positive series, one step for each term. */
function erfSeries(x: number, counter: RunCounter): number {
  let term = x;
  let sum = x;
  const twoX2 = 2 * x * x;
  for (let n = 1; n < MAX_TERMS; n += 1) {
    counter.step();
    term *= twoX2 / (2 * n + 1);
    sum += term;
    if (term <= sum * 1e-17) break;
  }
  return TWO_OVER_ROOT_PI * expNegSquare(x) * sum;
}

/**
 * erfc(x) for x >= 0.5, by the continued fraction evaluated from a fixed depth back to its
 * first term. The backward evaluation adds no growing rounding error. The depth 90/x^2 + 10
 * leaves a truncation error below 4e-16 relative from x = 0.5 (370 terms) to large x (10
 * terms), checked against a 400-digit series for x from 0.5 to 26.
 */
function erfcFraction(x: number, counter: RunCounter): number {
  if (x > 27) return 0; // e^(-x^2) < 2^-1074: the result underflows to 0.
  const depth = Math.ceil(90 / (x * x)) + 10;
  counter.step(depth);
  const b0 = 2 * x * x + 1;
  let t = b0 + 4 * depth;
  for (let k = depth; k >= 1; k -= 1) t = b0 + 4 * (k - 1) - ((2 * k - 1) * (2 * k)) / t;
  return ONE_OVER_ROOT_PI * expNegSquare(x) * ((2 * x) / t);
}

/** erf(x) for every real x: an odd function. */
export function erf(x: number, counter: RunCounter): number {
  const a = Math.abs(x);
  const value = a < 2.5 ? erfSeries(a, counter) : 1 - erfcFraction(a, counter);
  return x < 0 ? -value : value;
}

/** erfc(x) for every real x: erfc(-x) = 2 - erfc(x). */
export function erfc(x: number, counter: RunCounter): number {
  if (x < 0) return 2 - erfc(-x, counter);
  return x < 0.5 ? 1 - erfSeries(x, counter) : erfcFraction(x, counter);
}

/**
 * The integral of ERF from `a` to `b`, both non-negative. Where both are 0.5 or more, the
 * difference of erfc keeps the digits that the difference of erf, near 1, loses.
 */
function erfBetween(a: number, b: number, counter: RunCounter): number {
  if (a >= 0.5 && b >= 0.5) return erfc(a, counter) - erfc(b, counter);
  return erf(b, counter) - erf(a, counter);
}

/** An entry of numbers only: each argument converts by `numberOf`, in order. */
function numbers(
  min: number,
  max: number,
  compute: (values: readonly (number | undefined)[], counter: RunCounter) => CalculatedValue
): FunctionEntry {
  const entry = eager(min, max, ONE, (args, context) => {
    const stop = firstStopOf(args);
    if (stop) return stop;
    const values: (number | undefined)[] = [];
    for (const arg of args) {
      if (arg === null) {
        values.push(undefined);
        continue;
      }
      const n = numberOf(arg, context.counter);
      if (typeof n !== 'number') return n;
      values.push(n);
    }
    return compute(values, context.counter);
  });
  // An empty second argument, as in `ERF(1,)`, takes the default of an omitted one. The examples
  // of ADDRESS (18.17.7.6) and LINEST (18.17.7.195) read an empty optional argument this way.
  return max === 2 ? { ...entry, empty: 1 } : entry;
}

/** The entries of DELTA, GESTEP, ERF and ERFC, by folded name. */
export function errorFunctionEntries(): ReadonlyMap<string, FunctionEntry> {
  return new Map<string, FunctionEntry>([
    // 18.17.7.88: 1 when number-1 equals number-2; number-2 omitted is 0.
    ['DELTA', numbers(1, 2, ([a, b]) => numberResult(a === (b ?? 0) ? 1 : 0))],
    // 18.17.7.136: 1 when number >= step; step omitted is 0.
    ['GESTEP', numbers(1, 2, ([a, b]) => numberResult(a! >= (b ?? 0) ? 1 : 0))],
    [
      'ERF',
      // 18.17.7.108 states #NUM! for a negative bound, although the integral has a value there.
      // ERF.PRECISE gives that value.
      numbers(1, 2, ([a, b], counter) => {
        if (a! < 0 || (b !== undefined && b < 0)) return errorValue('#NUM!');
        return numberResult(b === undefined ? erf(a!, counter) : erfBetween(a!, b, counter));
      }),
    ],
    [
      'ERFC',
      // 18.17.7.109 states #NUM! for a negative bound, as for ERF.
      numbers(1, 1, ([a], counter) =>
        a! < 0 ? errorValue('#NUM!') : numberResult(erfc(a!, counter))
      ),
    ],
  ]);
}

/**
 * The entries of the extension names ERF.PRECISE and ERFC.PRECISE. ECMA-376 has no subclause
 * for them. Each takes one number and gives the integral of its name, which is defined for every
 * real number. That definition is their evidence. `entries` adds them with its `extensions`
 * option, which the connected writer sets.
 */
export function errorFunctionExtensions(): ReadonlyMap<string, FunctionEntry> {
  return new Map<string, FunctionEntry>([
    ['ERF.PRECISE', numbers(1, 1, ([a], counter) => numberResult(erf(a!, counter)))],
    ['ERFC.PRECISE', numbers(1, 1, ([a], counter) => numberResult(erfc(a!, counter)))],
  ]);
}
