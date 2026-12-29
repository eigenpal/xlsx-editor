/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The rounding and division calls of the arithmetic family (server-workbook-calculation task 4.3).
// Each parameter takes one number (`args.ts`). The divisions are exact decimals (`decimal.ts`).
//
// - Digits. ROUNDDOWN (ECMA-376 Part 1, 18.17.7.279), ROUNDUP (18.17.7.280) and TRUNC
//   (18.17.7.332) round to a multiple of a power of ten, toward zero or away from zero. A digits
//   argument with a fraction drops it toward zero, as the first set does for ROUND (design D5 of
//   `workbook-formulas`), when its integer part is definite (`integer-part.ts`). TRUNC takes 0
//   digits when they are omitted or empty.
// - Multiples. CEILING (18.17.7.33), FLOOR (18.17.7.125), ISO.CEILING (18.17.7.182),
//   ECMA.CEILING (18.17.7.104) and MROUND (18.17.7.221) round to a multiple of the step, so
//   `CEILING(1.5,0.1)` is 1.5 and `FLOOR(0.234,0.01)` is 0.23, as their examples give.
//   - CEILING and ECMA.CEILING round up, away from zero, and a negative x with a positive
//     significance rounds toward zero. 18.17.7.33 states that reading in its argument table and
//     also gives #NUM! for different signs. The engine keeps the argument table, as 18.17.7.104
//     does, and gives #NUM! for a positive x with a negative significance.
//   - FLOOR rounds toward zero and gives #NUM! for different signs (18.17.7.125).
//   - ISO.CEILING takes the magnitude of the significance and 1 when it is omitted or empty.
//   - MROUND rounds half away from zero and gives #NUM! for different signs (18.17.7.221).
//   - A step of 0 gives 0 in ECMA.CEILING (18.17.7.104) and ISO.CEILING (18.17.7.182). The
//     subclauses of CEILING, FLOOR and MROUND do not state it, so these calls are refused.
// - INT (18.17.7.169) rounds down. EVEN (18.17.7.111) and ODD (18.17.7.240) round away from zero
//   to an even or an odd integer. EVEN(0) is 0, and ODD(0) is 1, the nearest odd integer. An ODD of
//   a magnitude of 2^53 or more is refused: no double there is odd.
// - One rule for each call of this file: when the shortest decimal of x and its decimal at 15
//   significant digits give different results, the call is refused, as for 4.35*100. The 15-digit
//   reading of design D3 is a rule of ROUND only. So these calls never take it silently, and
//   `TRUNC`, `INT`, `QUOTIENT` and `FLOOR` cannot disagree about one number.
// - MOD (18.17.7.218) gives the remainder with the sign of y. QUOTIENT (18.17.7.265) gives the
//   integer portion of the exact quotient. 18.17.7.218 leaves a y of 0 unspecified, and 18.17.7.265
//   is silent: both give #DIV/0!, the error of a division by zero (18.17.3). `modulo` and
//   `integerQuotient` name the calls that they refuse.
//
// Each call does a fixed amount of work: a digits argument is held to the range of the doubles,
// and no loop or allocation takes its size from a value.
import { errorValue, numberResult } from '../../../formula/formula-values';
import type { FunctionEntry } from '../../functions/table';
import { decimal15, integerPart } from '../integer-part';
import { EXACT, numeric, refuse } from './args';
import { integerQuotient, modulo, readingsOf, roundTo, settled, type Direction } from './decimal';

/** An entry that rounds x at a digits argument, toward zero or away from it. */
const digits = (name: string, min: number, direction: Direction, empty?: number) =>
  numeric(
    min,
    2,
    ([x, d = 0]) => {
      if (x === 0) return numberResult(0);
      const whole = integerPart(d);
      if (whole === undefined) return refuse(name);
      // Each decimal reading is a multiple of 10^-400, and 10^400 is past the double range (18.17.5.4).
      const places = Math.max(-400, Math.min(400, whole));
      return roundTo(name, x!, settled(1n, 0 - places), direction);
    },
    empty
  );

/**
 * An entry that takes an x of a magnitude below `limit` to an integer. The two readings of x must
 * agree (see the header).
 */
const integer = (name: string, compute: (x: number) => number, limit = Infinity) =>
  numeric(1, 1, ([x]) => {
    if (Math.abs(x!) >= limit) return refuse(name);
    const value = compute(x!);
    if (!Number.isInteger(x) && value !== compute(decimal15(x!))) return refuse(name);
    return numberResult(value);
  });

/** CEILING and ECMA.CEILING (18.17.7.33, 18.17.7.104). */
const ceiling = (name: string) =>
  numeric(2, 2, ([x, s]) => {
    if (s === 0 && name === 'CEILING') return refuse(name);
    if (x === 0 || s === 0) return numberResult(0);
    if (x! > 0 && s! < 0) return errorValue('#NUM!');
    // A negative x with a positive significance rounds toward zero (18.17.7.33).
    return roundTo(name, x!, readingsOf(s!), x! > 0 === s! > 0 ? 'up' : 'down');
  });

/** FLOOR and MROUND: a step of 0 is refused, and different signs are #NUM!. */
const sameSign = (name: string, direction: Direction) =>
  numeric(2, 2, ([x, step]) => {
    if (step === 0) return refuse(name);
    if (x === 0) return numberResult(0);
    if (x! > 0 !== step! > 0) return errorValue('#NUM!');
    return roundTo(name, x!, readingsOf(step!), direction);
  });

/** The entries of the rounding and division calls, by folded name. */
export const ROUNDING: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  ['CEILING', ceiling('CEILING')],
  ['ECMA.CEILING', ceiling('ECMA.CEILING')],
  [
    'EVEN',
    integer('EVEN', (x) => {
      const even = Math.ceil(Math.ceil(Math.abs(x)) / 2) * 2;
      return x < 0 ? -even : even;
    }),
  ],
  ['FLOOR', sameSign('FLOOR', 'down')],
  ['INT', integer('INT', Math.floor)],
  [
    'ISO.CEILING',
    numeric(
      1,
      2,
      ([x, s = 1]) =>
        x === 0 || s === 0
          ? numberResult(0)
          : roundTo('ISO.CEILING', x!, readingsOf(Math.abs(s)), x! > 0 ? 'up' : 'down'),
      // An empty significance is the default 1, as an omitted one is.
      1
    ),
  ],
  ['MOD', numeric(2, 2, ([x, y]) => (y === 0 ? errorValue('#DIV/0!') : modulo(x!, y!)))],
  ['MROUND', sameSign('MROUND', 'nearest')],
  [
    'ODD',
    integer(
      'ODD',
      (x) => {
        const up = Math.ceil(Math.abs(x));
        const odd = up % 2 === 0 ? up + 1 : up;
        return x < 0 ? -odd : odd;
      },
      EXACT
    ),
  ],
  [
    'QUOTIENT',
    numeric(2, 2, ([n, d]) => (d === 0 ? errorValue('#DIV/0!') : integerQuotient(n!, d!))),
  ],
  ['ROUNDDOWN', digits('ROUNDDOWN', 2, 'down')],
  ['ROUNDUP', digits('ROUNDUP', 2, 'up')],
  // An empty digits argument is 0, as an omitted one is.
  ['TRUNC', digits('TRUNC', 1, 'down', 1)],
]);
