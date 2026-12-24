/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// These reductions use ECMA-376 Part 1, 18.17.7. The numbered choices and
// the handling of nested totals have workbook tests in writer-totals.test.ts
// and writer-visibility.test.ts. A reference reads facts from the pinned
// snapshot. An array expression no longer carries cell positions.
//
// The call is `AGGREGATE(function, options, ...)`:
//
// - `function` and `options` take one value each, convert to a number by design D3, and must be
//   integers: a fraction, or a number outside the table below, is not calculated (no evidence
//   gives its error code or its truncation). An error or an unsupported value stops the call.
// - Functions 1 to 13 take references. Functions 14 to 19 take data and a position.
//   They follow AVERAGE, COUNT, COUNTA, MAX, MIN, PRODUCT, STDEV, STDEVP, SUM,
//   VAR, VARP, MEDIAN and MODE (ECMA-376 Part 1, 18.17.7.18, 18.17.7.52,
//   18.17.7.53, 18.17.7.205, 18.17.7.212, 18.17.7.261, 18.17.7.299,
//   18.17.7.301, 18.17.7.306, 18.17.7.338, 18.17.7.340, 18.17.7.209
//   and 18.17.7.219), then LARGE, SMALL, PERCENTILE and QUARTILE
//   (18.17.7.189, 18.17.7.295, 18.17.7.248 and 18.17.7.264).
//   The last two selectors use the exclusive ranks in extra-ranks/exclusive.ts.
// - The options, 0 to 7: 0 to 3 leave out each cell that holds a nested total; 1, 3, 5 and 7
//   leave out each cell of a hidden or filtered row; 2, 3, 6 and 7 leave out error values. A
//   filtered row with an option that keeps hidden rows counts as the profile decides
//   (`filteredRows`). Only rows matter: a hidden column changes nothing, as for SUBTOTAL
//   (18.17.7.305). The row and total facts apply to the cells of a reference only; the items of
//   an array have no row.
// - Work (design D6): a reference reads its existing cells only, one step each, in sheet order,
//   and the first value that stops the call ends it; no later argument is evaluated. Each number
//   that a median or a position keeps is one step, and a sort counts its comparisons first
//   (`Sample`). The profile callbacks are called once for each existing cell that a read reaches,
//   and the total callback only for an option that leaves out nested totals.
// - The result is one number (or an error, or a refusal). The call never gives an array, so
//   nothing spills.
import {
  errorValue,
  numberResult,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../../formula/formula-values';
import type { Reference, StackValue } from '../../evaluate';
import {
  numberArg,
  type ArgumentKind,
  type FunctionArg,
  type FunctionContext,
  type FunctionEntry,
} from '../../functions/table';
import { ARRAY_OPERATION, isMultiValue } from '../../range-reads';
import { interpolate, notCalculated, Sample } from '../order-statistics/values';
import { Product } from '../reductions/lists';
import { Moments } from '../reductions/binary';
import { Total } from '../reductions/total';
import { modes } from '../extra-ranks/mode-mult';
import { exclusiveAt } from '../extra-ranks/exclusive';
import { rowStateOf, totalOf, type AggregateProfile } from './profile';

const NAME = 'AGGREGATE';
const refuse = (): Unsupported => notCalculated(NAME);

/** The functions that this entry calculates, by their number. */
type Fn =
  | 'average'
  | 'stdev'
  | 'stdevp'
  | 'var'
  | 'varp'
  | 'mode'
  | 'exclusive'
  | 'exclusiveQuarter'
  | 'count'
  | 'counta'
  | 'max'
  | 'min'
  | 'product'
  | 'sum'
  | 'median'
  | 'large'
  | 'small'
  | 'percentile'
  | 'quartile';

/** The supported function numbers. Every other number is not calculated. */
export const AGGREGATE_FUNCTIONS: ReadonlyMap<number, Fn> = new Map<number, Fn>([
  [1, 'average'],
  [2, 'count'],
  [3, 'counta'],
  [4, 'max'],
  [5, 'min'],
  [6, 'product'],
  [7, 'stdev'],
  [8, 'stdevp'],
  [9, 'sum'],
  [10, 'var'],
  [11, 'varp'],
  [12, 'median'],
  [13, 'mode'],
  [14, 'large'],
  [15, 'small'],
  [16, 'percentile'],
  [17, 'quartile'],
  [18, 'exclusive'],
  [19, 'exclusiveQuarter'],
]);

/** The functions of the array form: a data set, then k. */
const ARRAY_FORM: ReadonlySet<Fn> = new Set<Fn>([
  'large',
  'small',
  'percentile',
  'quartile',
  'exclusive',
  'exclusiveQuarter',
]);

/** What one option leaves out. */
interface Leaves {
  readonly totals: boolean;
  readonly hidden: boolean;
  readonly errors: boolean;
}

/** The parameter kinds: the function and the options take one value, every other argument many. */
const KIND = (index: number): ArgumentKind => (index < 2 ? 'one' : 'many');

/** An integer from a one-value argument, or what stops the call. */
function integerOf(arg: FunctionArg, context: FunctionContext): number | Stop {
  if (arg === null) return refuse();
  const n = numberArg(arg as OperandValue | Unsupported, context.counter);
  if (typeof n !== 'number') return n;
  return Number.isInteger(n) ? n : refuse();
}

/** The value of a k argument that takes many values: one cell or one item, else refused. */
function oneValue(arg: FunctionArg, context: FunctionContext): OperandValue | Stop {
  if (arg === null) return refuse();
  if (arg.kind === 'unsupported') return arg;
  if (arg.kind === 'reference' || arg.kind === 'array') {
    if (isMultiValue(arg)) return ARRAY_OPERATION;
    let read: OperandValue = { kind: 'empty' };
    const bad = context.values(arg, (value) => {
      read = value;
      return false;
    });
    return bad ?? read;
  }
  return arg;
}

/** The k of LARGE or SMALL: a number or a logical value; empty or text is #VALUE!. */
function positionOf(value: OperandValue, direct: boolean, context: FunctionContext): number | Stop {
  if (direct && value.kind !== 'empty') return numberArg(value, context.counter);
  if (value.kind === 'number') return value.value;
  if (value.kind === 'boolean') return value.value ? 1 : 0;
  return value.kind === 'error' ? value : errorValue('#VALUE!');
}

/** The entry of AGGREGATE for `profile`, or an entry that refuses each call without one. */
export function aggregateEntry(provided?: AggregateProfile): FunctionEntry {
  return {
    min: 3,
    max: Number.POSITIVE_INFINITY,
    kind: KIND,
    start(count, context) {
      const profile = provided ?? context.rowFacts;
      let taken = 0;
      let stop: Stop | undefined;
      let fn: Fn | undefined;
      let leaves: Leaves = { totals: false, hidden: false, errors: false };
      let k = 0;
      let counted = 0;
      // SUM and AVERAGE add as the functions do. The spreads keep exact sums.
      const total = new Total();
      const moments = new Moments();
      let low = Number.POSITIVE_INFINITY;
      let high = Number.NEGATIVE_INFINITY;
      const product = new Product();
      const sample = new Sample(context.counter);

      /** One value that counts: by the rule of the function, a number to use, or a stop. */
      const use = (value: OperandValue): Stop | undefined => {
        if (value.kind === 'error') {
          if (leaves.errors || fn === 'count') return undefined;
          if (fn !== 'counta') return value;
        }
        if (fn === 'counta') {
          if (value.kind !== 'empty') counted += 1;
          return undefined;
        }
        if (value.kind !== 'number') return undefined;
        const n = value.value;
        counted += 1;
        if (fn === 'sum' || fn === 'average') total.add(n);
        else if (fn === 'stdev' || fn === 'stdevp' || fn === 'var' || fn === 'varp') {
          context.counter.step();
          moments.add(n, true);
        } else if (fn === 'max') high = Math.max(high, n);
        else if (fn === 'min') low = Math.min(low, n);
        else if (fn === 'product') product.multiply(n);
        else if (fn !== 'count') sample.add(n);
        return undefined;
      };

      /** Whether the cell at (row, col) of `ref` counts by the profile, or what stops the call. */
      const counts = (p: AggregateProfile, ref: Reference, row: number, col: number) => {
        const state = rowStateOf(p, ref.sheet, row, leaves.hidden);
        if (state === null) return refuse();
        if (state !== 'visible') {
          if (leaves.hidden) return false;
          if (state === 'filtered') {
            if (p.filteredRows === undefined) return refuse();
            if (p.filteredRows === 'excluded') return false;
          }
        }
        if (leaves.totals) {
          const total = totalOf(p, ref.sheet, row, col);
          if (total === null) return refuse();
          if (total !== 'none') return false;
        }
        return true;
      };

      /** Each counted value of a reference, or what stops the call. */
      const scanReference = (p: AggregateProfile, ref: Reference): Stop | undefined => {
        let out: Stop | undefined;
        const bad = context.values(ref, (value, row, col) => {
          const keep = counts(p, ref, row, col);
          if (keep !== true) {
            if (keep !== false) out = keep;
            return keep === false;
          }
          out = use(value);
          return out === undefined;
        });
        return bad ?? out;
      };

      /** Each item of an array: no row facts apply. */
      const scanArray = (arg: StackValue): Stop | undefined => {
        let out: Stop | undefined;
        const bad = context.values(arg, (value) => {
          out = use(value);
          return out === undefined;
        });
        return bad ?? out;
      };

      const take = (index: number, arg: FunctionArg): Stop | undefined => {
        if (profile === undefined) return refuse();
        if (index === 0) {
          const n = integerOf(arg, context);
          if (typeof n !== 'number') return n;
          fn = AGGREGATE_FUNCTIONS.get(n);
          if (fn === undefined) return refuse();
          if (ARRAY_FORM.has(fn) ? count !== 4 : count < 3) return refuse();
          return undefined;
        }
        if (index === 1) {
          const n = integerOf(arg, context);
          if (typeof n !== 'number') return n;
          if (n < 0 || n > 7) return refuse();
          leaves = { totals: n <= 3, hidden: n % 2 === 1, errors: n % 4 >= 2 };
          return undefined;
        }
        if (arg === null) return refuse();
        if (arg.kind === 'error' || arg.kind === 'unsupported') return arg;
        if (ARRAY_FORM.has(fn!) && index === 3) return takeK(arg);
        if (arg.kind === 'reference') return scanReference(profile, arg);
        if (arg.kind === 'array' && ARRAY_FORM.has(fn!)) return scanArray(arg);
        return refuse();
      };

      /** The k of the array form: a position, a fraction or a quarter, checked as its function. */
      const takeK = (arg: StackValue): Stop | undefined => {
        const value = oneValue(arg, context);
        if (value.kind === 'unsupported' || value.kind === 'error') return value;
        const direct = arg.kind !== 'reference' && arg.kind !== 'array';
        if (fn === 'large' || fn === 'small') {
          const at = positionOf(value, direct, context);
          if (typeof at !== 'number') return at;
          k = at;
          return undefined;
        }
        const v = numberArg(value, context.counter);
        if (typeof v !== 'number') return v;
        const quarter = fn === 'quartile' || fn === 'exclusiveQuarter';
        if (quarter ? v < 0 || v > 4 : v < 0 || v > 1) return errorValue('#NUM!');
        k = quarter ? Math.trunc(v) / 4 : v;
        return undefined;
      };

      const value = (): StackValue => {
        switch (fn!) {
          case 'count':
          case 'counta':
            return numberResult(counted);
          case 'sum':
            return numberResult(total.sum);
          case 'average':
            return counted ? numberResult(total.mean()) : errorValue('#DIV/0!');
          case 'stdev':
          case 'stdevp':
          case 'var':
          case 'varp': {
            const corrected = fn === 'stdev' || fn === 'var';
            if (counted <= Number(corrected)) return errorValue('#DIV/0!');
            return numberResult(moments.spread(corrected, fn === 'stdev' || fn === 'stdevp'));
          }
          case 'mode': {
            context.counter.step(2 * sample.size);
            const first = modes(sample.values())[0];
            return first === undefined ? errorValue('#N/A') : numberResult(first);
          }
          case 'exclusive':
          case 'exclusiveQuarter':
            return exclusiveAt(sample.sorted(), k);
          case 'max':
            return numberResult(counted === 0 ? 0 : high);
          case 'min':
            return numberResult(counted === 0 ? 0 : low);
          case 'product':
            // No committed evidence gives a product of no number, as for PRODUCT.
            return counted === 0 ? refuse() : numberResult(product.value());
          case 'median': {
            if (sample.size === 0) return refuse();
            const sorted = sample.sorted();
            const mid = sorted.length >> 1;
            if (sorted.length % 2 === 1) return numberResult(sorted[mid]!);
            const a = sorted[mid - 1]!;
            const b = sorted[mid]!;
            const both = (a + b) / 2;
            return numberResult(Number.isFinite(both) ? both : a / 2 + b / 2);
          }
          case 'large':
          case 'small': {
            const n = sample.size;
            if (n === 0) return refuse();
            if (k <= 0) return errorValue('#NUM!');
            const at = Math.ceil(k);
            if (at > n) return errorValue('#NUM!');
            const sorted = sample.sorted();
            return numberResult(sorted[fn === 'large' ? n - at : at - 1]!);
          }
          case 'percentile':
          case 'quartile':
            if (sample.size === 0) return refuse();
            return numberResult(interpolate(sample.sorted(), k));
        }
      };

      return {
        next: () => (stop === undefined && taken < count ? taken : undefined),
        take(index, arg) {
          taken = index + 1;
          stop = take(index, arg);
        },
        value: () => stop ?? value(),
      };
    },
  };
}
