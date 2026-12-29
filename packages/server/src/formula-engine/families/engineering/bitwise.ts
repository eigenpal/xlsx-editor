/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The extension names BITAND, BITOR, BITXOR, BITLSHIFT and BITRSHIFT. ECMA-376 has no subclause
// for them. Their evidence is the mathematical definition of their names on non-negative
// integers, so they calculate only where that definition is unambiguous. `entries` adds them with
// its `extensions` option, which the connected writer sets:
//
// - each number is an integer from 0 to 2^48 - 1, so its bits are exact in a double;
// - a shift is an integer from 0 to 53, and a left shift keeps its result below 2^48.
//
// Every other input is not calculated, rather than given an error code that no evidence fixes.
import { numberResult } from '../../../formula/formula-values';
import { eager, ONE, type FunctionEntry } from '../../functions/table';
import { firstStopOf, notCalculated, numberOf } from './engineering-args';

/** 2^48: the first number past the bits that these functions take. */
const LIMIT = 2 ** 48;
/** 2^24: the split of a number into two exact halves of 24 bits. */
const HALF = 2 ** 24;

const isBits = (n: number): boolean => Number.isInteger(n) && n >= 0 && n < LIMIT;

/** A bit operation of two 48-bit numbers, on two halves of 24 bits. */
function bits(a: number, b: number, op: (x: number, y: number) => number): number {
  const high = op(Math.floor(a / HALF), Math.floor(b / HALF));
  const low = op(a % HALF, b % HALF);
  return high * HALF + low;
}

/** An entry of two numbers. */
function binary(
  name: string,
  compute: (a: number, b: number) => number | undefined
): FunctionEntry {
  return eager(2, 2, ONE, (args, context) => {
    const stop = firstStopOf(args);
    if (stop) return stop;
    const a = numberOf(args[0]!, context.counter);
    if (typeof a !== 'number') return a;
    const b = numberOf(args[1]!, context.counter);
    if (typeof b !== 'number') return b;
    const value = compute(a, b);
    return value === undefined ? notCalculated(name) : numberResult(value);
  });
}

/** n shifted by s bits, or undefined outside the definition above. */
function shift(n: number, s: number, left: boolean): number | undefined {
  if (!isBits(n) || !Number.isInteger(s) || s < 0 || s > 53) return undefined;
  if (!left) return Math.floor(n / 2 ** s);
  const value = n * 2 ** s;
  return value < LIMIT ? value : undefined;
}

/** The entries of the bit extension names, by folded name. */
export function bitwiseExtensions(): ReadonlyMap<string, FunctionEntry> {
  const both = (op: (x: number, y: number) => number) => (a: number, b: number) =>
    isBits(a) && isBits(b) ? bits(a, b, op) : undefined;
  return new Map<string, FunctionEntry>([
    [
      'BITAND',
      binary(
        'BITAND',
        both((x, y) => x & y)
      ),
    ],
    [
      'BITOR',
      binary(
        'BITOR',
        both((x, y) => x | y)
      ),
    ],
    [
      'BITXOR',
      binary(
        'BITXOR',
        both((x, y) => x ^ y)
      ),
    ],
    ['BITLSHIFT', binary('BITLSHIFT', (n, s) => shift(n, s, true))],
    ['BITRSHIFT', binary('BITRSHIFT', (n, s) => shift(n, s, false))],
  ]);
}
