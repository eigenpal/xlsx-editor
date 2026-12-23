/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The math group of the formula engine (design D5, task 6.1): ROUND (ECMA-376 Part 1,
// 18.17.7.278) and ABS (18.17.7.1). Each parameter takes one value.
//
// - ROUND rounds the decimal form of x at 15 significant digits, half away from zero (design
//   D3): `ROUND(2.675,2)` is 2.68, and `ROUND(-1.475,2)` is -1.48, as the examples of
//   18.17.7.278 give. ECMA-376 does not state how a digits argument with a fraction becomes an
//   integer: the measured record decides, and drops the fraction toward zero
//   (`RoundFraction`, `RoundNegativeFraction`, design D5). The work is the same for each digits
//   value: no loop or allocation takes a number from the file.
// - An error or an unsupported argument stops the call, as an operator's operand does (design
//   D3): an unsupported argument first, then the leftmost error. So the call evaluates each
//   argument before it gives a value (`eager`), and a reached unsupported input always wins.
import {
  firstStop,
  numberResult,
  type OperandValue,
  type Unsupported,
} from '../../formula/formula-values';
import { eager, numberArg, ONE, type FunctionArg, type FunctionEntry } from './table';

/**
 * `x` rounded at `digits` decimal places from the decimal form of `x` at 15 significant digits,
 * half away from zero. A negative `digits` rounds to the left of the decimal point.
 */
export function roundHalfAway(x: number, digits: number): number {
  if (x === 0 || !Number.isFinite(x)) return x;
  // The decimal form at 15 significant digits: d.dddddddddddddd e±n.
  return roundDecimalForm(x, digits, Math.abs(x).toExponential(14));
}

/** `x` rounded from `form`, a decimal form of its magnitude that `toExponential` gives. */
export function roundDecimalForm(x: number, digits: number, form: string): number {
  const [mantissa, power] = form.split('e') as [string, string];
  const significand = mantissa.replace('.', '');
  const exponent = Number(power);
  // The count of significant digits that stay.
  const keep = exponent + 1 + digits;
  let value: number;
  if (keep >= significand.length) value = Number(form);
  else if (keep < 0) value = 0;
  else {
    const head = keep === 0 ? 0 : Number(significand.slice(0, keep));
    const up = significand.charCodeAt(keep) >= 0x35; // '5' to '9' round up
    value = Number(`${head + (up ? 1 : 0)}e${exponent + 1 - keep}`);
  }
  return x < 0 ? -value : value;
}

/** The one-value arguments of a call, as one value each. */
const one = (arg: FunctionArg) => arg as OperandValue | Unsupported;

/** The entries of the math group, by folded name. */
export const MATH: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  [
    'ROUND',
    eager(2, 2, ONE, (args, context) => {
      const x = one(args[0]);
      const digits = one(args[1]);
      const stop = firstStop(x, digits);
      if (stop) return stop;
      const a = numberArg(x, context.counter);
      if (typeof a !== 'number') return a;
      const d = numberArg(digits, context.counter);
      if (typeof d !== 'number') return d;
      return numberResult(roundHalfAway(a, Math.trunc(d)));
    }),
  ],
  [
    'ABS',
    eager(1, 1, ONE, (args, context) => {
      const x = numberArg(one(args[0]), context.counter);
      return typeof x === 'number' ? numberResult(Math.abs(x)) : x;
    }),
  ],
]);
