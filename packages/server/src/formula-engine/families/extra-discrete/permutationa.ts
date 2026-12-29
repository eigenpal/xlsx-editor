/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// PERMUTATIONA of the extra discrete family (server-workbook-calculation task 4.4), by the
// signature of `profile.ts`: the number of ordered selections of number-chosen items from number
// kinds, with repetition, number ^ number-chosen.
//
// - The arguments truncate as those of PERMUT (ECMA-376 Part 1, 18.17.7.250) do in the
//   regression family (`regression/scalars.ts`): toward zero, and a negative argument above -1
//   is not calculated, as the subclause does not say whether its check comes before the
//   truncation. A number such as 4.35*100, whose integer part is not definite, is not calculated
//   (`integer-part.ts`). A negative argument is #NUM!, as for PERMUT. PERMUT also needs number >=
//   number-chosen; a selection with repetition does not, so that condition is not read.
// - 0 ^ 0 is 1: one empty selection.
// - The power is an exact integer product, one step for each factor, so the result is the
//   double nearest to the exact count. Every factor is 2 or more once 0 and 1 are read apart, so
//   the product passes the double range within 1025 factors, and stops there as #NUM!, the
//   value of a result that is not finite (design D3).
import { errorValue, numberResult } from '../../../formula/formula-values';
import type { FunctionEntry } from '../../functions';
import { discreteEntry, notCalculated, wholes } from '../discrete/args';

/** The largest finite double, as an integer. */
const LARGEST = 2n ** 1024n - 2n ** 971n;

export const permutationa = (): FunctionEntry =>
  discreteEntry(['number', 'number'], (values, context) => {
    const [number, chosen] = values as [number, number];
    if ((number < 0 && number > -1) || (chosen < 0 && chosen > -1))
      return notCalculated('PERMUTATIONA');
    if (number < 0 || chosen < 0) return errorValue('#NUM!');
    const counts = wholes([number, chosen] as const);
    if (!counts) return notCalculated('PERMUTATIONA');
    const [n, k] = counts;
    if (k === 0) return numberResult(1);
    if (n === 0 || n === 1) return numberResult(n);
    const base = BigInt(n);
    let product = 1n;
    for (let i = 0; i < k; i += 1) {
      context.counter.step();
      product *= base;
      if (product > LARGEST) return errorValue('#NUM!');
    }
    return numberResult(Number(product));
  });
