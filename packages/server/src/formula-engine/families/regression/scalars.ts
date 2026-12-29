/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The scalar functions: FISHER (ECMA-376 Part 1, 18.17.7.122), FISHERINV (18.17.7.123), PERMUT
// (18.17.7.250) and STANDARDIZE (18.17.7.298).
//
// - Each argument is one number: a reference gives its implicit intersection, an empty cell is
//   0, a logical value is 1 or 0, and the text of a number converts. A value of several cells
//   where one value is expected is `array-operation`.
// - FISHER: `ln((1 + x) / (1 - x)) / 2`, the inverse hyperbolic tangent. x of -1 or less, or of
//   1 or more, is #NUM!, as stated.
// - FISHERINV: `(e^(2y) - 1) / (e^(2y) + 1)`, the hyperbolic tangent. The first example of
//   18.17.7.123 gives 0.405321309 for -0.43. The formula of the same subclause gives that
//   magnitude with a minus sign, and it defines the function, so the formula decides.
// - PERMUT: `n! / (n - k)!`, with n and k truncated to integers. n < 0, k < 0, or n < k is
//   #NUM!, as stated. A negative argument above -1 truncates to 0: the subclause does not say
//   whether the check comes before the truncation, so such a call is not calculated. Nor is a
//   call with an argument such as 4.35*100, whose rounding can change its integer part
//   (`decimals.ts`). The product counts one step for each factor; every factor but the last is
//   2 or more, so the product passes the double range, and stops as #NUM!, within 1100 factors.
// - STANDARDIZE: `(x - mean) / standard-dev`. A standard-dev of 0 or less is #NUM!, as stated.
//
// Each argument goes in order (`inOrder`): the first value that stops the call ends it.
import { errorValue, numberResult } from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import type { FunctionContext, FunctionEntry } from '../../functions/table';
import { coefficient, ratio } from '../reductions/binary';
import { integerPart } from './decimals';
import { fixed, notCalculated, oneNumber } from './values';

/** An entry of `count` one-value numbers and a value from them. */
function numbers(
  name: string,
  count: number,
  result: (args: readonly number[], context: FunctionContext) => StackValue
): FunctionEntry {
  return fixed(
    count,
    count,
    () => 'one',
    (context) => {
      const args: number[] = [];
      return {
        take(_index, value) {
          const n = oneNumber(value, context, name);
          if (typeof n !== 'number') return n;
          args.push(n);
          return undefined;
        },
        value: () => result(args, context),
      };
    }
  );
}

function fisher([x]: readonly number[]): StackValue {
  if (x! <= -1 || x! >= 1) return errorValue('#NUM!');
  return numberResult(Math.atanh(x!));
}

const fisherInv = ([y]: readonly number[]): StackValue => numberResult(Math.tanh(y!));

function permut([number, chosen]: readonly number[], context: FunctionContext): StackValue {
  if (number! <= -1 || chosen! <= -1) return errorValue('#NUM!');
  if (number! < 0 || chosen! < 0) return notCalculated('PERMUT');
  const n = integerPart(number!);
  const k = integerPart(chosen!);
  if (n === undefined || k === undefined) return notCalculated('PERMUT');
  if (n < k) return errorValue('#NUM!');
  let product = 1;
  // The loop ends at k factors, or when the product leaves the double range (see the header).
  for (let i = 0; i < k && Number.isFinite(product); i += 1) {
    context.counter.step(1);
    product *= n - i;
  }
  return numberResult(product);
}

function standardize([x, mean, sd]: readonly number[]): StackValue {
  if (sd! <= 0) return errorValue('#NUM!');
  return numberResult(ratio(coefficient(x!) - coefficient(mean!), coefficient(sd!)));
}

/** The scalar entries of the family, by folded name. */
export const SCALAR_FUNCTIONS: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  ['FISHER', numbers('FISHER', 1, fisher)],
  ['FISHERINV', numbers('FISHERINV', 1, fisherInv)],
  ['PERMUT', numbers('PERMUT', 2, permut)],
  ['STANDARDIZE', numbers('STANDARDIZE', 3, standardize)],
]);
