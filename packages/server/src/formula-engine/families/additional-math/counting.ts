/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// COMBINA of the additional math family: the number of ways to choose k items from n kinds, with
// repetition, C(n + k - 1, k). See writer-engineering-extensions.test.ts.
//
// - Each parameter takes one number (`numeric` of the arithmetic family).
// - n must be a whole number of at least 1, k a whole number of at least 0, and n + k - 1 below
//   2^53. A fraction, n of 0 or less and k below 0 are refused: no subclause says that a fraction
//   is truncated, or gives an error code for the others.
// - The value is an exact integer product, as COMBIN of the arithmetic family takes it: min(k,
//   n - 1) factors, each an exact division, one step each. Each partial product C(b + i, i), with
//   b >= i, is at least 2^i, so the loop stops after at most 1025 factors, at the first partial
//   product past the double range. That value is not finite, so it is #NUM! (18.17.5.4).
import { errorValue, numberResult } from '../../../formula/formula-values';
import type { FunctionContext, FunctionEntry } from '../../functions/table';
import { EXACT, numeric, refuse } from '../arithmetic/args';

/** The largest finite double, as an integer. */
const LARGEST = 2n ** 1024n - 2n ** 971n;

/** C(n + k - 1, k), or undefined past the double range. */
function multiset(n: number, k: number, context: FunctionContext): bigint | undefined {
  const m = BigInt(Math.min(k, n - 1));
  const base = BigInt(n) + BigInt(k) - 1n - m;
  let product = 1n;
  for (let i = 1n; i <= m; i += 1n) {
    context.counter.step();
    product = (product * (base + i)) / i;
    if (product > LARGEST) return undefined;
  }
  return product;
}

/** The entry of COMBINA. */
export const COMBINA: FunctionEntry = numeric(2, 2, ([number, chosen], context) => {
  const n = number!;
  const k = chosen!;
  if (!Number.isInteger(n) || !Number.isInteger(k)) return refuse('COMBINA');
  // n + k - 1 < 2^53, without the rounding of a double sum: 2^53 - n is exact for n <= 2^53.
  if (n < 1 || k < 0 || k > EXACT - n) return refuse('COMBINA');
  const value = multiset(n, k, context);
  return value === undefined ? errorValue('#NUM!') : numberResult(Number(value));
});
