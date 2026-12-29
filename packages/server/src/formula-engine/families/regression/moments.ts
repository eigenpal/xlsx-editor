/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The one-sample functions: each takes a list of values and gives one number.
//
// Readings, by the subclauses of ECMA-376 Part 1, 18.17.7:
// - AVEDEV (18.17.7.17), DEVSQ (18.17.7.89), GEOMEAN (18.17.7.135), HARMEAN (18.17.7.139),
//   KURT (18.17.7.188) and SKEW (18.17.7.292): a number, a logical value and the text of a
//   number written in the list count. In a reference or an array, only numbers count: text,
//   logical values and empty cells are ignored. An error stops the call, as in
//   `functions/aggregate.ts`.
// - STDEV (18.17.7.299), STDEVP (18.17.7.301), VAR (18.17.7.338) and VARP (18.17.7.340): as
//   above in the list. In a reference or an array, only numbers count: "Empty cells, logical
//   values, text, or error values in the array or reference are ignored", so an error there is
//   skipped too.
// - STDEVA (18.17.7.300), STDEVPA (18.17.7.302), VARA (18.17.7.339) and VARPA (18.17.7.341):
//   "Arguments that contain TRUE evaluate as 1; arguments that contain text or FALSE evaluate
//   as zero." So text written in the list is 0, the text of a number too. An empty cell is
//   skipped. Text in a reference or an array has no single reading: the same subclauses say
//   that such text is ignored, and their notes offer STDEV and VAR to exclude it. Such a call is
//   not calculated.
// - TRIMMEAN (18.17.7.330): the data set is an array or a reference of numbers; a number
//   written in its place is a set of one value (18.17.2.4). Another value written there is not
//   calculated.
//
// Results:
// - The variances divide the sum of the squared deviations from the mean by `n - 1` (sample)
//   or `n` (population). A sample of one number or fewer, or a population of none, is #DIV/0!,
//   as each subclause states. A list of equal numbers has no deviation: the result is 0.
// - AVEDEV: the mean of the absolute deviations. DEVSQ: the sum of the squared deviations.
// - KURT and SKEW: the formulas of 18.17.7.188 and 18.17.7.292. Fewer than four numbers for
//   KURT, fewer than three for SKEW, and a standard deviation of 0 are unspecified: not
//   calculated.
// - GEOMEAN: the n-th root of the product. HARMEAN: n over the sum of the reciprocals. A number
//   of 0 or less is #NUM!, as both subclauses state.
// - TRIMMEAN: a percent below 0, or of 1 or more, is #NUM!. The count to exclude is
//   `n * percent`, rounded down to a multiple of 2; half of it goes from each end of the sorted
//   numbers, and the result is the mean of the rest. A percent whose rounding can change that
//   count is not calculated (`decimals.ts`).
// - A list of no number is not stated for AVEDEV, DEVSQ, GEOMEAN, HARMEAN, SKEW and TRIMMEAN:
//   not calculated.
//
// Each argument goes in order (`inOrder`): the first value that stops the call ends it, and no
// later argument is evaluated. Each kept number, each pass over the numbers and each comparison
// of a sort counts on the run counter before the work.
import { errorValue, numberResult, type OperandValue } from '../../../formula/formula-values';
import type { RunCounter } from '../../engine-limits';
import type { FunctionEntry } from '../../functions/table';
import { Moments } from '../reductions/binary';
import { avedev, devsq, kurt, skew, spread } from './centered';
import { excludedFromEachEnd } from './decimals';
import {
  fixed,
  listNumber,
  meanOf,
  notCalculated,
  numberOnly,
  oneNumber,
  overList,
  Sample,
  scanValues,
  type Reading,
  type Rules,
  type Tally,
} from './values';

/** The readings of AVEDEV, DEVSQ, GEOMEAN, HARMEAN, KURT and SKEW. */
const LIST_RULES: Rules = { direct: listNumber, reference: numberOnly, array: numberOnly };

/** A number inside a reference or an array; every other value, an error too, is skipped. */
const numberIgnoringErrors = (value: OperandValue): Reading =>
  value.kind === 'number' ? value.value : 'skip';

/** The readings of STDEV, STDEVP, VAR and VARP. */
const OLD_RULES: Rules = {
  direct: listNumber,
  reference: numberIgnoringErrors,
  array: numberIgnoringErrors,
};

/** The readings of STDEVA, STDEVPA, VARA and VARPA. */
function aRules(name: string): Rules {
  const inside = (value: OperandValue): Reading => {
    if (value.kind === 'number') return value.value;
    if (value.kind === 'boolean') return value.value ? 1 : 0;
    if (value.kind === 'string') return notCalculated(name);
    return value.kind === 'error' ? value : 'skip';
  };
  return {
    direct: (value, context) => (value.kind === 'string' ? 0 : listNumber(value, context)),
    reference: inside,
    array: inside,
  };
}

/** GEOMEAN: the product stays near one, so a later large factor never repairs an underflow. */
function geomean(counter: RunCounter): Tally {
  let count = 0;
  let exponent = 0;
  let product = 1;
  let minimum = Infinity;
  let maximum = 0;
  return {
    add(value) {
      counter.step();
      count += 1;
      minimum = Math.min(minimum, value);
      if (minimum <= 0) return;
      maximum = Math.max(maximum, value);
      const shift = Math.min(1023, Math.floor(Math.log2(value)));
      exponent += shift;
      product *= value / 2 ** shift;
      if (product >= 2) {
        product /= 2;
        exponent += 1;
      } else if (product < 1) {
        product *= 2;
        exponent -= 1;
      }
    },
    value() {
      if (count === 0) return notCalculated('GEOMEAN');
      if (minimum <= 0) return errorValue('#NUM!');
      if (minimum === maximum) return numberResult(minimum);
      const shift = Math.floor(exponent / count);
      const fraction = (exponent - shift * count) / count;
      const average = product ** (1 / count) * 2 ** fraction * 2 ** shift;
      return numberResult(Math.min(maximum, Math.max(minimum, average)));
    },
  };
}

/** HARMEAN: the smallest number scales every reciprocal to a value between zero and one. */
function harmean(counter: RunCounter): Tally {
  const sample = new Sample(counter);
  let minimum = Infinity;
  return {
    add(value) {
      sample.add(value);
      minimum = Math.min(minimum, value);
    },
    value() {
      if (sample.size === 0) return notCalculated('HARMEAN');
      if (minimum <= 0) return errorValue('#NUM!');
      const sum = new Moments();
      for (const value of sample.pass()) sum.add(minimum / value, false);
      return numberResult(minimum * (sample.size / sum.sum()));
    },
  };
}

/** The data set of TRIMMEAN: numbers inside, a number written in its place, else refused. */
const TRIM_RULES: Rules = {
  direct: (value) => {
    if (value.kind === 'number') return value.value;
    return value.kind === 'error' ? value : notCalculated('TRIMMEAN');
  },
  reference: numberOnly,
  array: numberOnly,
};

const TRIMMEAN = fixed(
  2,
  2,
  (index) => (index === 0 ? 'many' : 'one'),
  (context) => {
    const sample = new Sample(context.counter);
    let percent = 0;
    return {
      take(index, value) {
        if (index === 0) return scanValues(value, context, TRIM_RULES, (n) => sample.add(n));
        const p = oneNumber(value, context, 'TRIMMEAN');
        if (typeof p !== 'number') return p;
        percent = p;
        return undefined;
      },
      value() {
        if (percent < 0 || percent >= 1) return errorValue('#NUM!');
        const n = sample.size;
        if (n === 0) return notCalculated('TRIMMEAN');
        const cut = excludedFromEachEnd(n, percent);
        if (cut === undefined) return notCalculated('TRIMMEAN');
        const sorted = sample.sorted();
        const rest = sorted.subarray(cut, n - cut);
        context.counter.step(rest.length);
        return numberResult(meanOf(rest));
      },
    };
  }
);

/** The one-sample entries of the family, by folded name. */
export const MOMENT_FUNCTIONS: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  ['AVEDEV', overList(LIST_RULES, avedev)],
  ['DEVSQ', overList(LIST_RULES, devsq)],
  ['GEOMEAN', overList(LIST_RULES, geomean)],
  ['HARMEAN', overList(LIST_RULES, harmean)],
  ['KURT', overList(LIST_RULES, kurt)],
  ['SKEW', overList(LIST_RULES, skew('SKEW', false))],
  ['STDEV', overList(OLD_RULES, spread(1, true))],
  ['STDEVP', overList(OLD_RULES, spread(0, true))],
  ['VAR', overList(OLD_RULES, spread(1, false))],
  ['VARP', overList(OLD_RULES, spread(0, false))],
  ['STDEVA', overList(aRules('STDEVA'), spread(1, true))],
  ['STDEVPA', overList(aRules('STDEVPA'), spread(0, true))],
  ['VARA', overList(aRules('VARA'), spread(1, false))],
  ['VARPA', overList(aRules('VARPA'), spread(0, false))],
  ['TRIMMEAN', TRIMMEAN],
]);
