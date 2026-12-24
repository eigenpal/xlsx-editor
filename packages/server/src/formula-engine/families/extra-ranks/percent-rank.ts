/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// PERCENTRANK.INC and PERCENTRANK.EXC of the extra ranks family (server-workbook-calculation task
// 4.4). ECMA-376 defines neither name. PERCENTRANK.INC follows PERCENTRANK
// (Part 1, 18.17.7.249), and PERCENTRANK.EXC is its exclusive form.
//
// - The data set reads as for PERCENTILE (`shared.ts`); x and significance take one value each
//   and convert by design D3.
// - The rank of a number of the set is the count of numbers below it over `n - 1` (INC), or that
//   count plus 1 over `n + 1` (EXC). An x between two numbers of the set takes the rank between
//   theirs, linearly ("PERCENTRANK interpolates").
// - The rank is truncated toward zero at `significance` decimal places (3 when omitted), as both
//   examples of Part 1, 18.17.7.249 give: 1/15 is 0.066, and 2/15 is 0.133. PERCENTRANK takes the
//   same arithmetic (`../order-statistics/percent-rank.ts`). It is exact on the shortest decimal
//   text of x and its neighbors (design D3), so a binary 0.56999999999999995 is 0.57. A
//   significance below 1 is #NUM! (Part 1, 18.17.7.249).
// - Not calculated, with no evidence of the result: a significance with a fraction or above 15;
//   an empty set; an INC set of one number (its rank divides by zero); and an x below the
//   smallest or above the largest number of the set.
// - Work: each kept number counts one step, and the two passes over the numbers count first.
import { errorValue, numberResult } from '../../../formula/formula-values';
import type { FunctionEntry } from '../../functions/table';
import { decimal15 } from '../integer-part';
import {
  DEFAULT_SIGNIFICANCE,
  MAX_SIGNIFICANCE,
  percentRank,
} from '../order-statistics/percent-rank';
import { Sample, scanValues } from '../order-statistics/values';
import { DATA_THEN_ONE, dataRules, fixed, notCalculated, oneNumber } from './shared';

/** PERCENTRANK.INC, or PERCENTRANK.EXC (`exclusive`). */
function percentRankEntry(name: string, exclusive: boolean): FunctionEntry {
  const rules = dataRules(name);
  return fixed(2, 3, DATA_THEN_ONE, (context) => {
    const sample = new Sample(context.counter);
    let x = 0;
    let significance = DEFAULT_SIGNIFICANCE;
    return {
      take(index, value) {
        if (index === 0) return scanValues(value, context, rules, (n) => sample.add(n));
        const v = oneNumber(value, context, name);
        if (typeof v !== 'number') return v;
        if (index === 1) x = v;
        else significance = v;
        return undefined;
      },
      value() {
        if (Math.max(significance, decimal15(significance)) < 1) return errorValue('#NUM!');
        if (!Number.isInteger(significance) || significance > MAX_SIGNIFICANCE)
          return notCalculated(name);
        const values = sample.values();
        const n = values.length;
        if (n === 0 || (!exclusive && n < 2)) return notCalculated(name);
        const rank = percentRank(values, x, significance, exclusive, context.counter);
        return rank === undefined ? notCalculated(name) : numberResult(rank);
      },
    };
  });
}

/** The percentage ranks, by folded name. */
export const PERCENT_RANKS: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  ['PERCENTRANK.INC', percentRankEntry('PERCENTRANK.INC', false)],
  ['PERCENTRANK.EXC', percentRankEntry('PERCENTRANK.EXC', true)],
]);
