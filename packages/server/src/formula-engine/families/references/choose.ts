/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// CHOOSE (ECMA-376 Part 1, 18.17.7.39): the argument of argument-list at the position of index.
//
// - index is one number (design D3), truncated to an integer (18.17.7.39). A position outside 1
//   to n is #VALUE! (18.17.7.39). An error or an unsupported index stops the call.
// - The call evaluates index and then only the argument that it selects, as IF evaluates only
//   the branch that it returns (design D5). So an argument that is not selected is never read,
//   and a connected run reports only the reads of the selected argument.
// - The selected argument has the parameter kind of the call (`own`): a reference stays a
//   reference in an argument that takes several values, as `SUM(CHOOSE(E1,F20:G20,H20:J24))` in
//   18.17.7.39 needs, and gives one value elsewhere.
// - An array index evaluates each element only in an array formula (18.17.7.39), which is a later
//   change: where one value is expected the array gives its first element (18.17.2.4), and in an
//   argument that takes several values it is `array-operation` (design D4).
// - An empty argument can be in argument-list. A selected empty argument has no stated value:
//   not calculated.
import { errorValue } from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import type { FunctionEntry } from '../../functions/table';
import { integerArg, notCalculated, one } from './values';

export const CHOOSE: FunctionEntry = {
  min: 2,
  max: Number.POSITIVE_INFINITY,
  empty: 1,
  kind: (index) => (index === 0 ? 'one' : 'own'),
  start(count, context) {
    let chosen = 0;
    let result: StackValue | undefined;
    return {
      next: () => (result !== undefined ? undefined : chosen),
      take(index, value) {
        if (index !== 0) {
          result = value ?? notCalculated('CHOOSE');
          return;
        }
        const n = integerArg('CHOOSE', one(value), context.counter);
        if (typeof n !== 'number') result = n;
        else if (n < 1 || n > count - 1) result = errorValue('#VALUE!');
        else chosen = n;
      },
      value: () => result!,
    };
  },
};
