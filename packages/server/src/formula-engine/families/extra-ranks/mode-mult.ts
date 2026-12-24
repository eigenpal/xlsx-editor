/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// MODE.MULT of the extra ranks family (server-workbook-calculation task 4.4). ECMA-376 defines no
// MODE.MULT; this engine reads its arguments as MODE (Part 1, 18.17.7.219) does and gives
// every most frequent value, where MODE gives the first.
//
// - A number or a logical value written in the list counts; text written there is #VALUE!, as for
//   MODE in this engine: the argument types of MODE hold no text (Part 1, 18.17.7.219). In a
//   reference or an array, only numbers count, and an error stops the call. Each argument goes in
//   order, and no argument after a stop is evaluated (design D6).
// - The result is a column array of each value that occurs most often, at least twice, in the
//   order of its first occurrence. No value that occurs twice gives #N/A.
// - The array goes only to an argument that takes several values, such as an argument of SUM.
//   In a cell, the result would need an array formula or a spill, which this engine does not
//   place, so the call is not calculated there.
// - Work: each kept number counts one step, the count updates and each item of the result count
//   before the work, and the result never holds more items than the numbers kept.
import { errorValue, numberResult, type CalculatedValue } from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import { inOrder, MANY, numberArg, type FunctionEntry } from '../../functions/table';
import { numberOnly, Sample, scanValues, type Rules } from '../order-statistics/values';
import { notCalculated } from './shared';

const NAME = 'MODE.MULT';

const RULES: Rules = {
  direct: (value, context) => {
    if (value.kind === 'string') {
      context.counter.step(value.text.length);
      return errorValue('#VALUE!');
    }
    return numberArg(value, context.counter);
  },
  reference: numberOnly,
  array: numberOnly,
};

/** Each most frequent value of `values`, first occurrence first; empty when none occurs twice. */
export function modes(values: readonly number[]): number[] {
  const counts = new Map<number, number>();
  let best = 1;
  for (const n of values) {
    const count = (counts.get(n) ?? 0) + 1;
    counts.set(n, count);
    if (count > best) best = count;
  }
  if (best < 2) return [];
  const out: number[] = [];
  const seen = new Set<number>();
  for (const n of values)
    if (counts.get(n) === best && !seen.has(n)) {
      seen.add(n);
      out.push(n);
    }
  return out;
}

const OVER_LIST = inOrder(1, Number.POSITIVE_INFINITY, MANY, (context) => {
  const sample = new Sample(context.counter);
  return {
    take: (value) => scanValues(value, context, RULES, (n) => sample.add(n)),
    value(): StackValue {
      const values = sample.values();
      // The count updates and the second pass, before the work.
      context.counter.step(2 * values.length);
      const found = modes(values);
      if (found.length === 0) return errorValue('#N/A');
      context.counter.step(found.length);
      const items: CalculatedValue[] = found.map((n) => numberResult(n));
      return { kind: 'array', rows: items.length, cols: 1, items };
    },
  };
});

/** MODE.MULT: calculated only in an argument that takes several values. */
export const MODE_MULT: FunctionEntry = {
  ...OVER_LIST,
  start(count, context) {
    if (context.kind !== 'many') {
      const refused = notCalculated(NAME);
      return { next: () => undefined, take: () => undefined, value: () => refused };
    }
    return OVER_LIST.start(count, context);
  },
};
