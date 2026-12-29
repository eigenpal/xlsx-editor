/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The reciprocal trigonometric and hyperbolic calls of the additional math family: COT, CSC, SEC,
// COTH, CSCH, SECH, ACOT and ACOTH.
// For the supported arguments, see writer-engineering-extensions.test.ts.
//
// Each entry takes one number (`numeric` of the arithmetic family: an unsupported argument, then
// an error, stops the call; a value converts by `toNumber`). It calculates only where the
// mathematical function has one real value that no convention chooses:
// - COT x = cos x / sin x, CSC x = 1 / sin x, COTH x = 1 / tanh x and CSCH x = 1 / sinh x, for
//   x other than 0. At 0 each has a pole, and no subclause gives its error code: refused.
//   No other double is a zero of sin or sinh.
// - SEC x = 1 / cos x and SECH x = 1 / cosh x, for every x: no double is a zero of cos or cosh.
// - ACOT x, for x > 0: the angle in (0, pi/2) whose cotangent is x. For x <= 0 two principal
//   ranges are in use, and no subclause chooses one: refused.
// - ACOTH x = atanh(1 / x), for |x| > 1. For |x| <= 1 it has no real value, and no subclause
//   gives the error code: refused.
// A result that is not finite is #NUM! (18.17.5.4), as for the arithmetic family.
//
// Each call does a fixed amount of work: no loop or allocation takes its size from a value.
import { numberResult } from '../../../formula/formula-values';
import type { FunctionEntry } from '../../functions/table';
import { numeric, refuse } from '../arithmetic/args';

/** An entry of one number whose value is `f(x)` inside `domain`, refused outside it. */
const unary = (name: string, f: (x: number) => number, domain: (x: number) => boolean) =>
  numeric(1, 1, ([x]) => (domain(x!) ? numberResult(f(x!)) : refuse(name)));

const always = () => true;
const nonzero = (x: number) => x !== 0;

/** The entries of the reciprocal calls, by folded name. */
export const RECIPROCAL: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  ['COT', unary('COT', (x) => Math.cos(x) / Math.sin(x), nonzero)],
  ['CSC', unary('CSC', (x) => 1 / Math.sin(x), nonzero)],
  ['SEC', unary('SEC', (x) => 1 / Math.cos(x), always)],
  ['COTH', unary('COTH', (x) => 1 / Math.tanh(x), nonzero)],
  ['CSCH', unary('CSCH', (x) => 1 / Math.sinh(x), nonzero)],
  ['SECH', unary('SECH', (x) => 1 / Math.cosh(x), always)],
  // atan2(1, x) is the angle of (x, 1): for x > 0 it is atan(1 / x), without rounding 1 / x.
  [
    'ACOT',
    unary(
      'ACOT',
      (x) => Math.atan2(1, x),
      (x) => x > 0
    ),
  ],
  [
    'ACOTH',
    unary(
      'ACOTH',
      (x) => Math.atanh(1 / x),
      (x) => Math.abs(x) > 1
    ),
  ],
]);
