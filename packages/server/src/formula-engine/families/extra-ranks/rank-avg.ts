/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// RANK.AVG of the extra ranks family (server-workbook-calculation task 4.4). ECMA-376 defines no
// RANK.AVG; it follows RANK (Part 1, 18.17.7.269) with one difference: numbers equal to `number`
// share the mean of the ranks that they hold, where RANK gives each of them the first one.
//
// - number and order take one value each and convert by design D3. number-list is a reference:
//   "Non-numeric values in this list are ignored", errors included. An array or a value there is
//   not calculated, as for RANK in this engine; so is an error written there.
// - With an order of 0, empty or omitted, the numbers rank in descending order; with any other
//   order, ascending. The rank is the count of numbers that sort before `number` plus the mean
//   of the positions of the equal ones: `before + (equal + 1) / 2`. A number that is not in the
//   list is #N/A.
// - Work: each kept number counts one step, and the pass over them counts first.
import { errorValue, numberResult, type Stop } from '../../../formula/formula-values';
import type { FunctionArg, FunctionEntry } from '../../functions/table';
import { Sample } from '../order-statistics/values';
import { notCalculated, oneNumber } from './shared';

const NAME = 'RANK.AVG';

/** RANK.AVG, by the rules in the header. */
export const RANK_AVG: FunctionEntry = {
  min: 2,
  max: 3,
  empty: 2,
  kind: (index) => (index === 1 ? 'many' : 'one'),
  start(count, context) {
    const sample = new Sample(context.counter);
    let x = 0;
    let ascending = false;
    let taken = 0;
    let stop: Stop | undefined;
    const take = (index: number, value: FunctionArg): Stop | undefined => {
      if (index === 0) {
        const v = oneNumber(value, context, NAME);
        if (typeof v !== 'number') return v;
        x = v;
        return undefined;
      }
      if (index === 1) {
        if (value === null) return notCalculated(NAME);
        if (value.kind === 'unsupported') return value;
        if (value.kind !== 'reference') return notCalculated(NAME);
        return context.values(value, (cell) => {
          if (cell.kind === 'number') sample.add(cell.value);
        });
      }
      if (value === null) return undefined;
      const order = oneNumber(value, context, NAME);
      if (typeof order !== 'number') return order;
      ascending = order !== 0;
      return undefined;
    };
    return {
      next: () => (stop === undefined && taken < count ? taken : undefined),
      take(index, value) {
        taken = index + 1;
        stop = take(index, value);
      },
      value() {
        if (stop !== undefined) return stop;
        const values = sample.values();
        // One pass over the numbers, before the work.
        context.counter.step(values.length);
        let before = 0;
        let equal = 0;
        for (const v of values) {
          if (v === x) equal += 1;
          else if (ascending ? v < x : v > x) before += 1;
        }
        return equal === 0 ? errorValue('#N/A') : numberResult(before + (equal + 1) / 2);
      },
    };
  },
};
