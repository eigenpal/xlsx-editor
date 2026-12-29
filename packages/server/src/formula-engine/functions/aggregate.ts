/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The aggregate group of the formula engine (design D5, task 6.1): SUM (ECMA-376 Part 1,
// 18.17.7.306), AVERAGE (18.17.7.18), MIN (18.17.7.212), MAX (18.17.7.205), COUNT (18.17.7.52),
// and COUNTA (18.17.7.53).
//
// - An argument written in the argument list counts by its subclause: a number, a logical value,
//   or the text of a number (design D3). In an array or a reference, only numbers count; empty
//   cells, logical values, and text are skipped. A reference reads its existing cells only, one
//   step each (design D4), and stops at its first unsupported input.
// - COUNT skips error values in an array or a reference, and an argument that is no number.
//   COUNTA counts each value that is not empty. Its subclause also ignores text in a reference;
//   the measured record decides, and counts text (`CountaText`, design D5).
// - Errors: the arguments go in order, and the first error or unsupported value stops the call
//   and is its value. The function reads each argument, and the cells of a reference argument,
//   before the evaluator evaluates the next argument, so no argument after the stop is
//   evaluated, and an incremental run and a full run reach the same inputs (design D6). An
//   error in an array or a reference stops SUM, AVERAGE, MIN, and MAX too: their subclauses
//   skip empty cells, logical values, and text only.
// - MIN and MAX of no numbers are 0 (18.17.7.205, 18.17.7.212). AVERAGE of no numbers divides by
//   zero: #DIV/0! (18.17.3). A result that is not finite is #NUM! (18.17.5.4): a SUM past the
//   double range is #NUM!, and an AVERAGE is #NUM! only when its mean is past the double range.
import { errorValue, numberResult } from '../../formula/formula-values';
import type { StackValue } from '../evaluate';
import { inOrder, MANY, numberArg, scanArg, type FunctionEntry, type ValueRule } from './table';

/** SUM, AVERAGE, MIN, and MAX: a number, a logical value, or the text of a number in the list. */
const NUMBERS: ValueRule<number> = {
  direct(value, context) {
    return numberArg(value, context.counter);
  },
  inside(value) {
    if (value.kind === 'number') return value.value;
    return value.kind === 'error' ? value : 'skip';
  },
};

/** COUNT: what converts to a number in the list, and numbers inside. Errors are skipped. */
const COUNTS: ValueRule<number> = {
  direct(value, context) {
    if (value.kind === 'error' || value.kind === 'empty') return 'skip';
    const n = numberArg(value, context.counter);
    if (typeof n === 'number') return n;
    // A text of letters is no number (#VALUE! in a number context): COUNT skips it. A text whose
    // reading depends on the locale stops the call (`text-conversion`, design D3).
    return n.kind === 'error' ? 'skip' : n;
  },
  inside(value) {
    return value.kind === 'number' ? value.value : 'skip';
  },
};

/** COUNTA: each value that is not empty, in the list and inside (`CountaText`). */
const VALUES: ValueRule<number> = {
  direct(value) {
    return value.kind === 'empty' ? 'skip' : 1;
  },
  inside(value) {
    return value.kind === 'empty' ? 'skip' : 1;
  },
};

/** A number of magnitude 2^512 or more goes to the large part of a sum, times 2^-64. */
const LARGE = 2 ** 512;
const SCALE = 2 ** 64;

/**
 * The numbers of a call: their count, their least and greatest value, and their sum. The sum is
 * also kept in two parts: the numbers of magnitude 2^512 or more, times 2^-64, and the others.
 * A power of two scales a double exactly, and neither part can leave the double range, so the
 * mean of numbers whose plain sum is not finite, such as `AVERAGE(1E308,1E308)`, is still the
 * double that it is.
 */
class Numbers {
  sum = 0;
  count = 0;
  low = Number.POSITIVE_INFINITY;
  high = Number.NEGATIVE_INFINITY;
  private large = 0;
  private small = 0;

  add(n: number): void {
    this.sum += n;
    this.count += 1;
    if (n < this.low) this.low = n;
    if (n > this.high) this.high = n;
    if (Math.abs(n) >= LARGE) this.large += n / SCALE;
    else this.small += n;
  }

  /**
   * The mean of a count above 0: the plain sum divided by the count, so an ordinary mean is the
   * double of that division. Only when the plain sum is not finite, the two parts give it.
   */
  mean(): number {
    if (Number.isFinite(this.sum)) return this.sum / this.count;
    return (this.large / this.count) * SCALE + this.small / this.count;
  }
}

/**
 * An aggregate of one or more arguments, each of several values, taken in order (`inOrder`):
 * the first value that stops the call ends it, and no later argument is evaluated.
 */
function aggregate(rule: ValueRule<number>, result: (numbers: Numbers) => StackValue) {
  return inOrder(1, Number.POSITIVE_INFINITY, MANY, (context) => {
    const numbers = new Numbers();
    const visit = (n: number) => numbers.add(n);
    return {
      take: (value) => scanArg(value, context, rule, visit),
      value: () => result(numbers),
    };
  });
}

/** The entries of the aggregate group, by folded name. */
export const AGGREGATE: ReadonlyMap<string, FunctionEntry> = new Map([
  // A sum that is not finite is #NUM! (18.17.5.4).
  ['SUM', { ...aggregate(NUMBERS, (n) => numberResult(n.sum)), arrayInput: 'sum' }],
  [
    'AVERAGE',
    aggregate(NUMBERS, (n) => (n.count === 0 ? errorValue('#DIV/0!') : numberResult(n.mean()))),
  ],
  ['MIN', aggregate(NUMBERS, (n) => numberResult(n.count === 0 ? 0 : n.low))],
  ['MAX', aggregate(NUMBERS, (n) => numberResult(n.count === 0 ? 0 : n.high))],
  ['COUNT', aggregate(COUNTS, (n) => numberResult(n.count))],
  ['COUNTA', aggregate(VALUES, (n) => numberResult(n.count))],
]);
