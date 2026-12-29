/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The trigonometric, hyperbolic, exponential and power calls of the arithmetic family
// (server-workbook-calculation task 4.3). Each parameter takes one number (`args.ts`).
//
// - Domains: ACOS (ECMA-376 Part 1, 18.17.7.4) and ASIN (18.17.7.12) give #NUM! outside [-1,+1].
//   ACOSH (18.17.7.5) gives #NUM! below 1, and ATANH (18.17.7.16) outside [-1,+1]. LN
//   (18.17.7.196) and LOG10 (18.17.7.198) give #NUM! for zero or a negative x. SQRT (18.17.7.296)
//   and SQRTPI (18.17.7.297) give #NUM! for a negative x. 18.17.3 calls each of these a domain
//   error. ATANH at -1 or +1 is not finite, so it is #NUM! too (18.17.5.4).
// - LOG (18.17.7.197) takes base 10 when the base is omitted. It gives #NUM! for an x or a base
//   of zero or less, in that order, and #DIV/0! for base 1. The entry takes no empty base: the
//   reading of `LOG(8,)` has no evidence, so the call is refused.
// - ATAN2 (18.17.7.15) is the arc tangent of y/x for the coordinates x and y, and #DIV/0! when
//   both are zero.
// - POWER (18.17.7.255) gives #NUM! for a negative x and a y that is not a whole number, and
//   #DIV/0! for an x of zero and a y of zero or less. This rule is for POWER only: the `^`
//   operator keeps the reading of design D3.
// - COSH (18.17.7.51), SINH (18.17.7.291), EXP (18.17.7.113) and POWER give #NUM! when the result
//   is too large. `numberResult` gives #NUM! for each result that is not finite (18.17.5.4).
// - PI (18.17.7.252), DEGREES (18.17.7.87), RADIANS (18.17.7.266), SIGN (18.17.7.289), ASINH
//   (18.17.7.13), ATAN (18.17.7.14), COS (18.17.7.50), SIN (18.17.7.290), TAN (18.17.7.316) and
//   TANH (18.17.7.317) have no domain error. The double functions of ECMA-262 compute them.
// - DEGREES, RADIANS and SQRTPI multiply before the last step. `scaled` keeps that product inside
//   the double range, so #NUM! means that the result is too large, never a product on the way.
//
// Each call does a fixed amount of work: no loop or allocation takes its size from a value.
import { errorValue, numberResult } from '../../../formula/formula-values';
import type { FunctionEntry } from '../../functions/table';
import { numeric } from './args';

/** An entry of one number whose value is `f(x)`, or `#NUM!` outside `domain`. */
const unary = (f: (x: number) => number, domain: (x: number) => boolean = () => true) =>
  numeric(1, 1, ([x]) => (domain(x!) ? numberResult(f(x!)) : errorValue('#NUM!')));

/**
 * `f(x)` for an `f` of degree `degree`. An x near the largest double is computed as a smaller x and
 * scaled back. Both scales are powers of two, so they change no digit of the result.
 */
const scaled = (f: (x: number) => number, degree: number) => (x: number) =>
  Math.abs(x) < 2 ** 1000 ? f(x) : f(x / 2 ** 20) * 2 ** (20 * degree);

const within1 = (x: number) => x >= -1 && x <= 1;
const positive = (x: number) => x > 0;
const notNegative = (x: number) => x >= 0;

/** The logarithm of x to `base`. Bases 2 and 10 use their exact functions, so `LOG(8,2)` is 3. */
function logarithm(x: number, base: number): number {
  if (base === 10) return Math.log10(x);
  if (base === 2) return Math.log2(x);
  return Math.log(x) / Math.log(base);
}

/** The entries of the trigonometric and power calls, by folded name. */
export const TRIGONOMETRY: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  ['ACOS', unary(Math.acos, within1)],
  ['ACOSH', unary(Math.acosh, (x) => x >= 1)],
  ['ASIN', unary(Math.asin, within1)],
  ['ASINH', unary(Math.asinh)],
  ['ATAN', unary(Math.atan)],
  [
    'ATAN2',
    numeric(2, 2, ([x, y]) =>
      x === 0 && y === 0 ? errorValue('#DIV/0!') : numberResult(Math.atan2(y!, x!))
    ),
  ],
  ['ATANH', unary(Math.atanh, within1)],
  ['COS', unary(Math.cos)],
  ['COSH', unary(Math.cosh)],
  ['DEGREES', unary(scaled((x) => (x * 180) / Math.PI, 1))],
  ['EXP', unary(Math.exp)],
  ['LN', unary(Math.log, positive)],
  [
    'LOG',
    numeric(1, 2, ([x, base = 10]) => {
      if (x! <= 0 || base <= 0) return errorValue('#NUM!');
      if (base === 1) return errorValue('#DIV/0!');
      return numberResult(logarithm(x!, base));
    }),
  ],
  ['LOG10', unary(Math.log10, positive)],
  ['PI', numeric(0, 0, () => numberResult(Math.PI))],
  [
    'POWER',
    numeric(2, 2, ([x, y]) => {
      if (x! < 0 && !Number.isInteger(y)) return errorValue('#NUM!');
      if (x === 0 && y! <= 0) return errorValue('#DIV/0!');
      return numberResult(x! ** y!);
    }),
  ],
  ['RADIANS', unary(scaled((x) => (x * Math.PI) / 180, 1))],
  ['SIGN', unary(Math.sign)],
  ['SIN', unary(Math.sin)],
  ['SINH', unary(Math.sinh)],
  ['SQRT', unary(Math.sqrt, notNegative)],
  [
    'SQRTPI',
    unary(
      scaled((x) => Math.sqrt(x * Math.PI), 0.5),
      notNegative
    ),
  ],
  ['TAN', unary(Math.tan)],
  ['TANH', unary(Math.tanh)],
]);
