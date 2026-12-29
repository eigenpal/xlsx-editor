/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The argument-list functions of the order statistics family (server-workbook-calculation task
// 4.2): AVERAGEA (ECMA-376 Part 1, 18.17.7.19), MAXA (18.17.7.206), MINA (18.17.7.213), MEDIAN
// (18.17.7.209), MODE (18.17.7.219) and COUNTBLANK (18.17.7.54).
//
// - Each argument goes in order, as in `functions/aggregate.ts`: the first value that stops the
//   call ends it, and no later argument is evaluated (design D6, "Inputs").
// - AVERAGEA: a logical value counts as 1 or 0, and the text of a number written in the list
//   counts as its number (design D3). In a reference or an array, a logical value counts, text
//   counts as 0 ("An array or cell reference argument that contains text evaluates to 0"), and
//   an empty cell is skipped. No value divides by zero: #DIV/0! (18.17.3).
// - MAXA and MINA: a logical value and the text of a number in the list count. In a reference, a
//   logical value counts as 1 or 0 and the text of a number as its number; other text and empty
//   cells are skipped. In an array, only numbers count, as the examples `MAXA({"ABC",TRUE})` and
//   `MINA({"ABC",TRUE})` give: 0. No number gives 0. The result is a number, its return type.
// - MEDIAN: a logical value and the text of a number in the list count. In a reference or an
//   array, only numbers count. The value of rank `n/2 + 1/2`, or the mean of ranks `n/2` and
//   `n/2 + 1`. A median of no number is not stated: the engine does not calculate it.
// - MODE: a number or a logical value in the list counts; the argument types of the subclause
//   hold no text, so text in the list is #VALUE! (18.17.2.2). In a reference or an array, only
//   numbers count. Of the most frequent values, the first that occurs in the list. No value that
//   occurs twice gives #N/A.
// - COUNTBLANK: one reference of one area. Each position of the area that holds no value, or a
//   text of no code units, counts. The work is in the existing cells: the count is the area size
//   less the cells that hold a value, so no position is visited that holds no cell. An array, a
//   value, or several areas are not stated: the engine does not calculate them.
import { Moments } from '../reductions/binary';
import { errorValue, numberResult, type OperandValue } from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import {
  inOrder,
  MANY,
  numberArg,
  type FunctionArg,
  type FunctionContext,
  type FunctionEntry,
} from '../../functions/table';
import {
  notCalculated,
  numberOnly,
  Sample,
  scanValues,
  textNumber,
  type Reading,
  type Rules,
} from './values';

/** A logical value as 1 or 0. */
const logical = (value: boolean) => (value ? 1 : 0);

/** A value of the list as a number by design D3: an error or an unsupported value stops. */
const listNumber = (value: OperandValue, context: FunctionContext) =>
  numberArg(value, context.counter);

/** AVERAGEA inside a reference or an array: a logical value, text as 0, and numbers. */
function averageInside(value: OperandValue): Reading {
  if (value.kind === 'number') return value.value;
  if (value.kind === 'boolean') return logical(value.value);
  if (value.kind === 'string') return 0;
  return value.kind === 'error' ? value : 'skip';
}

const AVERAGEA_RULES: Rules = {
  direct: listNumber,
  reference: averageInside,
  array: averageInside,
};

const EXTREME_RULES: Rules = {
  direct: listNumber,
  reference: (value, context) => {
    if (value.kind === 'boolean') return logical(value.value);
    if (value.kind === 'string') return textNumber(value.text, context.counter);
    return numberOnly(value);
  },
  array: numberOnly,
};

const MEDIAN_RULES: Rules = { direct: listNumber, reference: numberOnly, array: numberOnly };

const MODE_RULES: Rules = {
  direct: (value, context) => {
    if (value.kind === 'string') {
      context.counter.step(value.text.length);
      return errorValue('#VALUE!');
    }
    return listNumber(value, context);
  },
  reference: numberOnly,
  array: numberOnly,
};

/** A function of one or more arguments that keeps the numbers of all of them. */
function overList(rules: Rules, result: (sample: Sample, context: FunctionContext) => StackValue) {
  return inOrder(1, Number.POSITIVE_INFINITY, MANY, (context) => {
    const sample = new Sample(context.counter);
    const visit = (n: number) => sample.add(n);
    return {
      take: (value: FunctionArg) => scanValues(value, context, rules, visit),
      value: () => result(sample, context),
    };
  });
}

/** ECMA-376 Part 1, 18.17.7.19. Keep the sum exact until division. */
function mean(values: readonly number[]): StackValue {
  if (values.length === 0) return errorValue('#DIV/0!');
  const sample = new Moments();
  for (const n of values) sample.add(n, false);
  return numberResult(sample.mean());
}

function extreme(values: readonly number[], pick: (a: number, b: number) => number): StackValue {
  if (values.length === 0) return numberResult(0);
  let out = values[0]!;
  for (let i = 1; i < values.length; i += 1) out = pick(out, values[i]!);
  return numberResult(out);
}

function median(sample: Sample): StackValue {
  if (sample.size === 0) return notCalculated('MEDIAN');
  const sorted = sample.sorted();
  const n = sorted.length;
  const mid = n >> 1;
  if (n % 2 === 1) return numberResult(sorted[mid]!);
  const a = sorted[mid - 1]!;
  const b = sorted[mid]!;
  const both = (a + b) / 2;
  return numberResult(Number.isFinite(both) ? both : a / 2 + b / 2);
}

/** The first of the most frequent values, in list order; #N/A when no value occurs twice. */
function mode(sample: Sample, context: FunctionContext): StackValue {
  const values = sample.values();
  // One step for each count update, before the work.
  context.counter.step(values.length);
  const counts = new Map<number, number>();
  let best: number | undefined;
  let bestCount = 1;
  for (const n of values) {
    const count = (counts.get(n) ?? 0) + 1;
    counts.set(n, count);
    if (count > bestCount) {
      bestCount = count;
      best = n;
    }
  }
  if (best === undefined) return errorValue('#N/A');
  // A later value can reach the same count first: the first occurrence in the list decides.
  for (const n of values) if (counts.get(n) === bestCount) return numberResult(n);
  return numberResult(best);
}

/** COUNTBLANK of one argument, by the rule in the header. */
function countBlank(arg: FunctionArg, context: FunctionContext): StackValue {
  if (arg === null) return notCalculated('COUNTBLANK');
  if (arg.kind === 'unsupported') return arg;
  if (arg.kind !== 'reference' || arg.areas.length !== 1) return notCalculated('COUNTBLANK');
  const area = arg.areas[0]!;
  let held = 0;
  const bad = context.values(arg, (value) => {
    if (value.kind === 'empty' || (value.kind === 'string' && value.text.length === 0)) return;
    held += 1;
  });
  if (bad) return bad;
  const size = (area.bottom - area.top + 1) * (area.right - area.left + 1);
  return numberResult(size - held);
}

/** The argument-list entries of the family, by folded name. */
export const LIST_FUNCTIONS: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  ['AVERAGEA', overList(AVERAGEA_RULES, (s) => mean(s.values()))],
  ['MAXA', overList(EXTREME_RULES, (s) => extreme(s.values(), Math.max))],
  ['MINA', overList(EXTREME_RULES, (s) => extreme(s.values(), Math.min))],
  ['MEDIAN', overList(MEDIAN_RULES, (s) => median(s))],
  ['MODE', overList(MODE_RULES, (s, context) => mode(s, context))],
  [
    'COUNTBLANK',
    inOrder(1, 1, MANY, (context) => {
      let result: StackValue | undefined;
      return {
        take(value) {
          result = countBlank(value, context);
          return result.kind === 'unsupported' || result.kind === 'error' ? result : undefined;
        },
        value: () => result ?? notCalculated('COUNTBLANK'),
      };
    }),
  ],
]);
