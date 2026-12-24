/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.7.207 (MDETERM), 18.17.7.215 (MINVERSE) and
// 18.17.7.217 (MMULT). A reader first validates each rectangle of finite
// numbers. Keep exact products until the final division. Two large products
// can cancel even when neither product fits in a stored value. Each kernel
// charges its work before it does it (`weights.ts`).
import { coefficient, ratio, rounded } from '../reductions/binary';
import { bitsOf, productSteps, roundingSteps, twosOf, wordsOf } from './weights';

/** What a kernel charges its work on. `RunCounter` and `GraphBudget`-like meters fit. */
export interface Meter {
  step(units?: number): void;
}

/** A rectangular row-major grid of items. */
export interface Rectangle<T> {
  readonly rows: number;
  readonly cols: number;
  readonly items: readonly T[];
}

export type MatrixFailure = 'shape' | 'singular' | 'non-finite';

export type MatrixOutcome<T> =
  { readonly ok: true; readonly value: T } | { readonly ok: false; readonly reason: MatrixFailure };

const failed = (reason: MatrixFailure) => ({ ok: false as const, reason });
const done = <T>(value: T) => ({ ok: true as const, value });

/** A double is an integer multiple of 2^-1074. */
const UNIT = 1074;

/** Integers with a common power of two taken out: each double is its integer times 2^-units. */
interface Scaled {
  readonly items: bigint[];
  readonly units: number;
  /** The bits of the largest magnitude. It is 0 when every item is 0. */
  readonly bits: number;
}

function scaled(items: readonly number[]): Scaled {
  const out: bigint[] = [];
  let combined = 0n;
  for (const item of items) {
    const value = coefficient(item);
    out.push(value);
    combined |= value < 0n ? -value : value;
  }
  if (combined === 0n) return { items: out, units: 0, bits: 0 };
  const shift = twosOf(combined);
  const by = BigInt(shift);
  for (let i = 0; i < out.length; i += 1) out[i] = out[i]! >> by;
  return { items: out, units: UNIT - shift, bits: bitsOf(combined >> by) };
}

/** The double nearest n times 2^-units. */
const nearest = (n: bigint, units: number): number =>
  units < UNIT ? rounded(n << BigInt(UNIT - units)) : rounded(n, 1n, units);

interface Elimination {
  /** The determinant of the integer rows, with the sign of the row exchanges. */
  readonly determinant: bigint;
  /** The last pivot: the determinant of the exchanged integer rows. */
  readonly pivot: bigint;
  readonly rows: readonly bigint[][];
  /** The units of each input row, in the order of the input. */
  readonly units: readonly number[];
  /** The input row that each position holds after the exchanges. */
  readonly order: readonly number[];
  /** The most bits of an entry of the result. */
  readonly bits: number;
}

/**
 * Take a common power of two out of each input row. If A = D B, B has integer
 * entries and D is diagonal with D[i,i] = 2^-units[i]. Column j of the
 * inverse of A is column j of the inverse of B times 2^units[j].
 *
 * The fraction-free elimination keeps minors of B. For the inverse, the same
 * row operations act on an identity matrix. Before step k its column of
 * row k holds the previous pivot in that row and 0 in every other row. After
 * the step it holds the previous pivot and the negated factors. The step no
 * longer needs column k of B, so the new column takes its place. Then n by n
 * integers hold the whole state.
 */
function eliminate(
  input: Rectangle<number>,
  invert: boolean,
  meter: Meter
): Elimination | 'singular' {
  const n = input.rows;
  const rows: bigint[][] = [];
  const units: number[] = [];
  const order: number[] = [];
  let rowBits = 1;
  // One conversion and one shift of each input.
  meter.step(n * n);
  for (let i = 0; i < n; i += 1) {
    const row = scaled(input.items.slice(i * n, (i + 1) * n));
    if (row.bits === 0) return 'singular';
    rows.push(row.items);
    units.push(row.units);
    order.push(i);
    rowBits = Math.max(rowBits, row.bits);
  }

  // A k-row minor has at most k times this many bits by the row norm bound.
  const bits = rowBits + Math.ceil(Math.log2(n) / 2);
  let sign = 1n;
  let previous = 1n;
  for (let k = 0; k < n; k += 1) {
    if (rows[k]![k] === 0n) {
      meter.step(n - k);
      let swap = k + 1;
      while (swap < n && rows[swap]![k] === 0n) swap += 1;
      if (swap === n) return 'singular';
      [rows[k], rows[swap]] = [rows[swap]!, rows[k]!];
      [order[k], order[swap]] = [order[swap]!, order[k]!];
      sign = -sign;
    }
    const top = rows[k]!;
    const pivot = top[k]!;
    // Two products and one exact division for each entry of a row.
    const words = wordsOf((k + 1) * bits);
    const charge = productSteps(invert ? n : n - k - 1, words, words);
    for (let i = invert ? 0 : k + 1; i < n; i += 1) {
      if (i === k) continue;
      meter.step(charge);
      const row = rows[i]!;
      const factor = row[k]!;
      // The numerator is an exact multiple of the previous pivot.
      for (let j = invert ? 0 : k + 1; j < n; j += 1)
        if (j !== k) row[j] = (pivot * row[j]! - factor * top[j]!) / previous;
      if (invert) row[k] = -factor;
    }
    if (invert) top[k] = previous;
    previous = pivot;
  }
  return { rows, pivot: previous, determinant: previous * sign, units, order, bits: n * bits };
}

/** MDETERM of a square matrix (18.17.7.207), including subnormal pivots. */
export function determinant(m: Rectangle<number>, meter: Meter): MatrixOutcome<number> {
  if (m.rows !== m.cols) return failed('shape');
  const result = eliminate(m, false, meter);
  if (result === 'singular') return done(0);
  const units = result.units.reduce((sum, value) => sum + value, 0);
  const value = nearest(result.determinant, units);
  return Number.isFinite(value) ? done(value === 0 ? 0 : value) : failed('non-finite');
}

/** MINVERSE of a square matrix (18.17.7.215). Only an exact zero pivot is singular. */
export function inverse(m: Rectangle<number>, meter: Meter): MatrixOutcome<Rectangle<number>> {
  if (m.rows !== m.cols) return failed('shape');
  const result = eliminate(m, true, meter);
  if (result === 'singular') return failed(result);
  const { rows, pivot, order, units } = result;
  const n = m.rows;
  const charge = n * roundingSteps(result.bits);
  const items = new Array<number>(n * n);
  for (let i = 0; i < n; i += 1) {
    meter.step(charge);
    for (let k = 0; k < n; k += 1) {
      // The column that took the place of column k belongs to the input row that was the pivot.
      const j = order[k]!;
      const shift = units[j]!;
      const numerator = rows[i]![k]!;
      const value =
        shift >= 0
          ? ratio(numerator << BigInt(shift), pivot)
          : ratio(numerator, pivot << BigInt(-shift));
      if (!Number.isFinite(value)) return failed('non-finite');
      items[i * n + j] = value === 0 ? 0 : value;
    }
  }
  return done({ rows: n, cols: n, items });
}

/** The largest magnitude of a list of integers, or infinity when an item is not an integer. */
function integerBound(items: readonly number[]): number {
  let bound = 0;
  for (const item of items) {
    if (!Number.isInteger(item)) return Number.POSITIVE_INFINITY;
    bound = Math.max(bound, Math.abs(item));
  }
  return bound;
}

/**
 * MMULT: the product of two matrices (18.17.7.217). Integers whose sums of products stay below
 * 2^53 fit exactly in doubles. For other inputs the integers of `scaled` keep each product and
 * each sum exact, also when a product alone would round to zero or to infinity.
 */
export function multiply(
  left: Rectangle<number>,
  right: Rectangle<number>,
  meter: Meter
): MatrixOutcome<Rectangle<number>> {
  if (left.cols !== right.rows) return failed('shape');
  const { rows, cols: inner } = left;
  const { cols } = right;
  meter.step(rows * cols + left.items.length + right.items.length);
  const items: number[] = [];
  const bound = integerBound(left.items) * integerBound(right.items) * inner;
  if (bound <= Number.MAX_SAFE_INTEGER) {
    const charge = productSteps(cols * inner, 1, 1);
    for (let i = 0; i < rows; i += 1) {
      meter.step(charge);
      for (let j = 0; j < cols; j += 1) {
        let sum = 0;
        for (let k = 0; k < inner; k += 1)
          sum += left.items[i * inner + k]! * right.items[k * cols + j]!;
        items.push(sum === 0 ? 0 : sum);
      }
    }
    return done({ rows, cols, items });
  }
  meter.step(left.items.length + right.items.length);
  const a = scaled(left.items);
  const b = scaled(right.items);
  const units = a.units + b.units;
  const charge =
    productSteps(cols * inner, wordsOf(a.bits), wordsOf(b.bits)) +
    cols * roundingSteps(a.bits + b.bits);
  for (let i = 0; i < rows; i += 1) {
    meter.step(charge);
    for (let j = 0; j < cols; j += 1) {
      let sum = 0n;
      for (let k = 0; k < inner; k += 1) sum += a.items[i * inner + k]! * b.items[k * cols + j]!;
      const value = nearest(sum, units);
      if (!Number.isFinite(value)) return failed('non-finite');
      items.push(value === 0 ? 0 : value);
    }
  }
  return done({ rows, cols, items });
}
