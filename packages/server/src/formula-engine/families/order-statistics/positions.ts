/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The position functions of the order statistics family (server-workbook-calculation task 4.2):
// LARGE (ECMA-376 Part 1, 18.17.7.189), SMALL (18.17.7.295), PERCENTILE (18.17.7.248), QUARTILE
// (18.17.7.264), PERCENTRANK (18.17.7.249) and RANK (18.17.7.269).
//
// - The data set is an array or a reference: only its numbers count, and an error in it stops
//   the call, as in `functions/aggregate.ts`. A number written in its place is a set of one
//   value (18.17.2.4). Another value written there, and an empty data set ("the return value is
//   unspecified"), are not calculated.
// - LARGE and SMALL: k ≤ 0, or k past the count of numbers, is #NUM!. k reads as one value: a
//   reference of several cells or an array of several items would give one result for each
//   item, which this engine does not calculate (`array-operation`, design D4). A k with a
//   fraction takes the next position up. A k such as 0.07*100, whose double and 15-digit
//   decimal give different positions, is not calculated (`integer-part.ts`). A k in a cell is a
//   number or a logical value; an empty cell or text there is #VALUE!.
// - PERCENTILE: k from 0 to 1, else #NUM!; the value at the position `(n - 1) * k` of the sorted
//   numbers, linearly between its neighbors, as the examples give (1.9 and 3.25). QUARTILE: the
//   result category below 0 or above 4 is #NUM!; otherwise PERCENTILE at a quarter of its
//   integer part. A category whose integer part is not definite, or that is above 4 only in its
//   double, is not calculated.
// - PERCENTRANK: the count of numbers below x over `n - 1`, linearly between the two nearest
//   numbers when x is not one of them, truncated toward zero at `significance` decimal places (3
//   when omitted), as the examples give (0.066 and 0.133). `percent-rank.ts` holds the arithmetic.
//   A significance below 1 is #NUM!. An x outside the numbers is #VALUE!. A significance with a
//   fraction or above 15, and a set of fewer than two numbers, are not calculated.
// - RANK: number-list is a reference ("Non-numeric values in this list are ignored", errors
//   included); an array or a value there is not calculated. The rank is 1 plus the count of
//   numbers that sort before number: greater ones for an order of 0, empty or omitted, smaller
//   ones for any other order. A number that is not in the list is #N/A.
// - Each argument goes in order (`inOrder`): the first value that stops the call ends it, and no
//   later argument is evaluated (design D6, "Inputs"). Each kept number, each comparison of a
//   sort and each pass over the numbers counts on the run counter before the work.
import {
  errorValue,
  numberResult,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import {
  inOrder,
  numberArg,
  type ArgumentKind,
  type FunctionArg,
  type FunctionContext,
  type FunctionEntry,
} from '../../functions/table';
import { ARRAY_OPERATION, isMultiValue } from '../../range-reads';
import { decimal15, integerPart } from '../integer-part';
import { DEFAULT_SIGNIFICANCE, MAX_SIGNIFICANCE, percentRank } from './percent-rank';
import { interpolate, notCalculated, numberOnly, Sample, scanValues, type Rules } from './values';

/** One call of a function of fixed arguments: each argument by its index, then the value. */
interface Steps {
  take(index: number, value: FunctionArg): Stop | undefined;
  value(): StackValue;
}

/** An entry whose arguments go in order (`inOrder`), with their index. */
function fixed(
  min: number,
  max: number,
  kind: (index: number) => ArgumentKind,
  begin: (context: FunctionContext) => Steps,
  empty?: number
): FunctionEntry {
  const entry = inOrder(min, max, kind, (context) => {
    const steps = begin(context);
    let index = 0;
    return { take: (value) => steps.take(index++, value), value: () => steps.value() };
  });
  return empty === undefined ? entry : { ...entry, empty };
}

/** The data set of a function: numbers inside, a number written in its place, else refused. */
function dataRules(name: string): Rules {
  return {
    direct: (value) => {
      if (value.kind === 'number') return value.value;
      return value.kind === 'error' ? value : notCalculated(name);
    },
    reference: numberOnly,
    array: numberOnly,
  };
}

/** A one-value argument as a number (design D3). */
const oneNumber = (value: FunctionArg, context: FunctionContext): number | Stop =>
  numberArg(value as OperandValue | Unsupported, context.counter);

/** A k of LARGE or SMALL in a cell or an array item: a number or a logical value. */
function cellPosition(value: OperandValue): number | Stop {
  if (value.kind === 'number') return value.value;
  if (value.kind === 'boolean') return value.value ? 1 : 0;
  return value.kind === 'error' ? value : errorValue('#VALUE!');
}

/** The k of LARGE or SMALL, by the rule in the header. */
function position(arg: FunctionArg, context: FunctionContext): number | Stop {
  if (arg === null) return errorValue('#VALUE!');
  if (arg.kind === 'unsupported') return arg;
  if (arg.kind === 'reference' || arg.kind === 'array') {
    if (isMultiValue(arg)) return ARRAY_OPERATION;
    let read: OperandValue = { kind: 'empty' };
    const bad = context.values(arg, (value) => {
      read = value;
      return false;
    });
    return bad ?? cellPosition(read);
  }
  if (arg.kind === 'empty') return errorValue('#VALUE!');
  return numberArg(arg, context.counter);
}

/** LARGE (`fromTop`) or SMALL. */
function kth(name: string, fromTop: boolean): FunctionEntry {
  const rules = dataRules(name);
  return fixed(
    2,
    2,
    () => 'many',
    (context) => {
      const sample = new Sample(context.counter);
      let k = 0;
      return {
        take(index, value) {
          if (index === 0) return scanValues(value, context, rules, (n) => sample.add(n));
          const at = position(value, context);
          if (typeof at !== 'number') return at;
          k = at;
          return undefined;
        },
        value() {
          const n = sample.size;
          if (n === 0) return notCalculated(name);
          if (k <= 0) return errorValue('#NUM!');
          const at = Math.ceil(k);
          if (at !== Math.ceil(decimal15(k))) return notCalculated(name);
          if (at > n) return errorValue('#NUM!');
          const sorted = sample.sorted();
          return numberResult(sorted[fromTop ? n - at : at - 1]!);
        },
      };
    }
  );
}

const DATA_THEN_ONE = (index: number): ArgumentKind => (index === 0 ? 'many' : 'one');

/** PERCENTILE, or QUARTILE (`quarter`), by the rules in the header. */
function percentile(name: string, quarter: boolean): FunctionEntry {
  const rules = dataRules(name);
  return fixed(2, 2, DATA_THEN_ONE, (context) => {
    const sample = new Sample(context.counter);
    let p = 0;
    return {
      take(index, value) {
        if (index === 0) return scanValues(value, context, rules, (n) => sample.add(n));
        const v = oneNumber(value, context);
        if (typeof v !== 'number') return v;
        if (!quarter) {
          p = v;
          return v < 0 || v > 1 ? errorValue('#NUM!') : undefined;
        }
        if (v < 0 || Math.min(v, decimal15(v)) > 4) return errorValue('#NUM!');
        const category = integerPart(v);
        if (category === undefined || v > 4) return notCalculated(name);
        p = category / 4;
        return undefined;
      },
      value() {
        if (sample.size === 0) return notCalculated(name);
        return numberResult(interpolate(sample.sorted(), p));
      },
    };
  });
}

/** PERCENTRANK, by the rules in the header. */
const PERCENTRANK = fixed(2, 3, DATA_THEN_ONE, (context) => {
  const sample = new Sample(context.counter);
  let x = 0;
  let significance = DEFAULT_SIGNIFICANCE;
  return {
    take(index, value) {
      if (index === 0)
        return scanValues(value, context, dataRules('PERCENTRANK'), (n) => sample.add(n));
      const v = oneNumber(value, context);
      if (typeof v !== 'number') return v;
      if (index === 1) x = v;
      else significance = v;
      return undefined;
    },
    value() {
      if (Math.max(significance, decimal15(significance)) < 1) return errorValue('#NUM!');
      const values = sample.values();
      if (values.length < 2 || !Number.isInteger(significance) || significance > MAX_SIGNIFICANCE)
        return notCalculated('PERCENTRANK');
      const rank = percentRank(values, x, significance, false, context.counter);
      return rank === undefined ? errorValue('#VALUE!') : numberResult(rank);
    },
  };
});

const RANK = fixed(
  2,
  3,
  (index) => (index === 1 ? 'many' : 'one'),
  (context) => {
    const sample = new Sample(context.counter);
    let x = 0;
    let ascending = false;
    return {
      take(index, value) {
        if (index === 0) {
          const v = oneNumber(value, context);
          if (typeof v !== 'number') return v;
          x = v;
          return undefined;
        }
        if (index === 1) {
          if (value === null || value.kind === 'unsupported') return value ?? undefined;
          if (value.kind !== 'reference') return notCalculated('RANK');
          const bad = context.values(value, (cell) => {
            if (cell.kind === 'number') sample.add(cell.value);
          });
          return bad;
        }
        if (value === null) return undefined;
        const order = oneNumber(value, context);
        if (typeof order !== 'number') return order;
        ascending = order !== 0;
        return undefined;
      },
      value() {
        const values = sample.values();
        // One pass over the numbers, before the work.
        context.counter.step(values.length);
        let before = 0;
        let found = false;
        for (const v of values) {
          if (v === x) found = true;
          else if (ascending ? v < x : v > x) before += 1;
        }
        return found ? numberResult(before + 1) : errorValue('#N/A');
      },
    };
  },
  2
);

/** The position entries of the family, by folded name. */
export const POSITION_FUNCTIONS: ReadonlyMap<string, FunctionEntry> = new Map<
  string,
  FunctionEntry
>([
  ['LARGE', kth('LARGE', true)],
  ['SMALL', kth('SMALL', false)],
  ['PERCENTILE', percentile('PERCENTILE', false)],
  ['QUARTILE', percentile('QUARTILE', true)],
  ['PERCENTRANK', PERCENTRANK],
  ['RANK', RANK],
]);
