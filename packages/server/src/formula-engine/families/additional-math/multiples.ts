/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// CEILING.MATH, CEILING.PRECISE, FLOOR.MATH and FLOOR.PRECISE use
// the positive significance cases in writer-engineering-scale.test.ts.
// Each parameter takes one number (`numbersOf` of the arithmetic family). Each entry calculates
// only the reading that its name fixes: CEILING rounds x up, toward +infinity, and FLOOR rounds
// it down, toward -infinity, to a multiple of a positive significance, 1 when it is omitted.
// Use the same exact integer path and decimal rounding as the arithmetic family.
//
// Refused, as no record decides them:
// - a significance of 0 or less, and an empty significance argument;
// - any mode argument of CEILING.MATH and FLOOR.MATH, whatever its value: its reading for a
//   negative x is not recorded, and the entry does not guess that it has none for a positive x.
//   The refusal comes before any argument value, an error included: no record gives the order.
//
// Each call does a fixed amount of work: no loop or allocation takes its size from a value.
import { numberResult } from '../../../formula/formula-values';
import { eager, ONE, type FunctionEntry } from '../../functions/table';
import { numbersOf, refuse } from '../arithmetic/args';
import { readingsOf, roundTo } from '../arithmetic/decimal';

/** An entry of `name`: x, then an optional positive significance, and at most `max` arguments. */
const toMultiple = (name: string, round: 'ceil' | 'floor', max: number) =>
  eager(1, max, ONE, (args, context) => {
    // A mode argument is never calculated.
    if (args.length > 2) return refuse(name);
    const numbers = numbersOf(args, context);
    if (!Array.isArray(numbers)) return numbers;
    const [x, s = 1] = numbers as [number, number?];
    if (!(s > 0)) return refuse(name);
    if (x === 0) return numberResult(0);
    const away = (round === 'ceil') === x > 0;
    return roundTo(name, x, readingsOf(s), away ? 'up' : 'down');
  });

/** The entries of the multiples, by folded name. */
export const MULTIPLES: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  ['CEILING.MATH', toMultiple('CEILING.MATH', 'ceil', 3)],
  ['CEILING.PRECISE', toMultiple('CEILING.PRECISE', 'ceil', 2)],
  ['FLOOR.MATH', toMultiple('FLOOR.MATH', 'floor', 3)],
  ['FLOOR.PRECISE', toMultiple('FLOOR.PRECISE', 'floor', 2)],
]);
