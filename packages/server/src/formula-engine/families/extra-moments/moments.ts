/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The one-sample extension spellings of the extra moments family: STDEV.S, STDEV.P, VAR.S, VAR.P and SKEW.P. None is a predefined function name of
// ECMA-376 Part 1, 18.17.2.4, so the standard leaves each call unspecified. Each entry follows
// the rules that the standard states for the nearest predefined function, and every case that
// those statements do not settle is `function-not-calculated` with the name, never a guess.
//
// - STDEV.S, STDEV.P, VAR.S and VAR.P follow STDEV (18.17.7.299), STDEVP (18.17.7.301), VAR
//   (18.17.7.338) and VARP (18.17.7.340). A number, a logical value and the text of a number
//   written in the list count, and other text stops the call. In a reference or an array only
//   numbers count, and empty cells, logical values and text are ignored. The variance divides
//   the sum of the squared deviations from the mean by `n - 1` (sample) or `n` (population). As
//   stated, a sample of one number or fewer, or a population of none, is #DIV/0!. Equal numbers
//   give 0 exactly.
// - An error inside a reference or an array: the four predefined functions state that they
//   ignore it. That rule is theirs alone. STDEVA, AVERAGE and SUM give the error, so nothing
//   settles it for the extension spellings: not calculated. A result there would hide a broken
//   input.
// - SKEW.P has no predefined counterpart. It follows the value rules of SKEW (18.17.7.292): the
//   values written in the list as above, and in a reference or an array only numbers, where an
//   error stops the call. Its result is the population form of the moment of SKEW:
//   `sum((x - mean)^3) / n / (sum((x - mean)^2) / n)^(3/2)`. No number, and a standard deviation
//   of 0 (one number, or equal numbers), have no stated value: not calculated.
//
// All spellings use the same exact centered moments. Only the final result is rounded.
//
// Work: each argument goes in order (`inOrder`), and the first value that stops the call ends
// it. Each number counts on the run counter before the work (`regression/centered.ts`).
import type { OperandValue } from '../../../formula/formula-values';
import type { FunctionEntry } from '../../functions/table';
import { skew, spread } from '../regression/centered';
import {
  listNumber,
  notCalculated,
  numberOnly,
  overList,
  type Reading,
  type Rules,
} from '../regression/values';

/** The value rules of a variance: an error inside a reference or an array is not calculated. */
function spreadRules(name: string): Rules {
  const inside = (value: OperandValue): Reading => {
    if (value.kind === 'number') return value.value;
    return value.kind === 'error' ? notCalculated(name) : 'skip';
  };
  return { direct: listNumber, reference: inside, array: inside };
}

/** The value rules of SKEW: an error inside a reference or an array stops the call. */
const SKEW_RULES: Rules = { direct: listNumber, reference: numberOnly, array: numberOnly };

export const MOMENT_FUNCTIONS: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  ['STDEV.S', overList(spreadRules('STDEV.S'), spread(1, true))],
  ['STDEV.P', overList(spreadRules('STDEV.P'), spread(0, true))],
  ['VAR.S', overList(spreadRules('VAR.S'), spread(1, false))],
  ['VAR.P', overList(spreadRules('VAR.P'), spread(0, false))],
  ['SKEW.P', overList(SKEW_RULES, skew('SKEW.P', true))],
]);
