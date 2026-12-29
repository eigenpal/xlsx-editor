/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers for the extra moments family: the evaluation helper of the regression family
// (`regression/__tests__/eval.ts`), with this family as the functions of the evaluation, and
// exact rational arithmetic for independent expected values.
import { expect } from 'bun:test';
import type { EngineLimits } from '../../../engine-limits';
import type { FunctionEntry } from '../../../functions/table';
import type { MemoryCell } from '../../../__tests__/memory-source';
import { entries as regression } from '../../regression/index';
import { GRID, run } from '../../regression/__tests__/eval';
import { entries } from '../index';

export { GRID };

/** This family and the regression family, for comparisons with the predefined names. */
export const BOTH: ReadonlyMap<string, FunctionEntry> = new Map([...regression(), ...entries()]);

/** The value of `text` over `cells` (the regression grid by default), with this family. */
export function calc(
  text: string,
  cells: Readonly<Record<string, MemoryCell>> = GRID,
  limits?: Partial<EngineLimits>,
  functions: ReadonlyMap<string, FunctionEntry> = entries()
) {
  return run(text, { cells, functions, ...(limits ? { limits } : {}) });
}

/** The value of `text` over the grid, with this family, as text. */
export const value = (text: string, cells?: Readonly<Record<string, MemoryCell>>) =>
  calc(text, cells).value;

/** Each formula and its value as text. */
export function expectAll(
  cases: readonly (readonly [string, string])[],
  cells?: Readonly<Record<string, MemoryCell>>
) {
  for (const [formula, want] of cases)
    expect([formula, value(formula, cells)]).toEqual([formula, want]);
}

/** An exact rational number: a numerator and a positive denominator. */
export interface Ratio {
  readonly n: bigint;
  readonly d: bigint;
}

const gcd = (a: bigint, b: bigint): bigint => {
  let x = a < 0n ? -a : a;
  let y = b;
  while (y !== 0n) [x, y] = [y, x % y];
  return x === 0n ? 1n : x;
};

export const ratio = (n: bigint, d: bigint = 1n): Ratio => {
  const sign = d < 0n ? -1n : 1n;
  const g = gcd(n, d < 0n ? -d : d);
  return { n: (sign * n) / g, d: (sign * d) / g };
};
export const add = (a: Ratio, b: Ratio) => ratio(a.n * b.d + b.n * a.d, a.d * b.d);
export const sub = (a: Ratio, b: Ratio) => ratio(a.n * b.d - b.n * a.d, a.d * b.d);
export const mul = (a: Ratio, b: Ratio) => ratio(a.n * b.n, a.d * b.d);
export const div = (a: Ratio, b: Ratio) => ratio(a.n * b.d, a.d * b.n);

/** A decimal literal as an exact ratio, such as "2.532" as 2532/1000. */
export function decimal(text: string): Ratio {
  const [whole, frac = ''] = text.replace('-', '').split('.');
  const n = BigInt(whole! + frac) * (text.startsWith('-') ? -1n : 1n);
  return ratio(n, 10n ** BigInt(frac.length));
}

/** The exact value of a finite double as a ratio: its 53-bit significand and binary exponent. */
export function exact(x: number): Ratio {
  if (x === 0) return ratio(0n);
  const view = new DataView(new ArrayBuffer(8));
  view.setFloat64(0, x);
  const bits = view.getBigUint64(0);
  const sign = bits >> 63n ? -1n : 1n;
  const e = Number((bits >> 52n) & 0x7ffn);
  const fraction = bits & ((1n << 52n) - 1n);
  const significand = e === 0 ? fraction : fraction | (1n << 52n);
  const power = (e === 0 ? 1 : e) - 1075;
  return power >= 0
    ? ratio(sign * significand * (1n << BigInt(power)))
    : ratio(sign * significand, 1n << BigInt(-power));
}

/** The double nearest a ratio, to within one rounding of each of two exact big integers. */
export function toNumber(r: Ratio): number {
  // Scale so both parts keep 60 significant bits before the one division.
  const shift = BigInt(Math.max(0, r.d.toString(2).length - 60));
  return Number(r.n >> shift) / Number(r.d >> shift);
}

/** The sum of `f` over a list of ratios. */
export const sum = (list: readonly Ratio[], f: (r: Ratio, i: number) => Ratio) =>
  list.reduce((acc, r, i) => add(acc, f(r, i)), ratio(0n));

/** The mean of a list of ratios. */
export const mean = (list: readonly Ratio[]) =>
  div(
    sum(list, (r) => r),
    ratio(BigInt(list.length))
  );

/** Whether a result text is within a relative `tolerance` of `expected`. */
export function expectRelative(formula: string, expected: number, tolerance: number) {
  const text = value(formula);
  const got = Number(text);
  const near = Number.isFinite(got) && Math.abs(got - expected) <= tolerance * Math.abs(expected);
  expect([formula, near ? 'near' : text, expected]).toEqual([formula, 'near', expected]);
}
