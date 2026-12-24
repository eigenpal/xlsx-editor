/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The list reductions: PRODUCT (ECMA-376 Part 1, 18.17.7.261) and SUMSQ
// (18.17.7.310). Each takes an argument list, as SUM does (`functions/aggregate.ts`):
//
// - A number, a logical value or the text of a number written in the list counts; text converts
//   as `numberArg` reads it, each code unit one step. In an array or a reference only numbers
//   count: "Empty cells, logical values, and text in the array or reference shall be ignored".
//   So a reference to one cell that holds TRUE adds nothing.
// - The arguments go in order. The first error or unsupported value stops the call and is its
//   value, and no later argument is evaluated. An error inside an array or a
//   reference stops it too: the subclauses ignore only empty cells, logical values and text.
// - A reference reads its existing cells only, one step each (`range-reads.ts`): the work
//   depends on the cells that exist, never on the size of the area.
// - With no number, the subclauses are silent. An empty sum of squares is 0, as SUM is. An
//   empty product has no committed evidence: PRODUCT is not calculated.
// - SUMSQ rounds each square and each addition, so it equals SUMPRODUCT of a range with itself
//   (`total.ts`).
// - A result that is not finite is #NUM! (18.17.5.4). A product keeps its scale apart in powers
//   of two (`Product`), so an intermediate product past the double range, such as
//   `PRODUCT(1E200,1E200,1E-300)`, does not stop a final value inside it.
import { numberResult, unsupported } from '../../../formula/formula-values';
import {
  inOrder,
  MANY,
  numberArg,
  scanArg,
  type FunctionEntry,
  type ValueRule,
} from '../../functions/table';

/** A number, a logical value or the text of a number in the list; numbers inside. */
export const LIST_NUMBERS: ValueRule<number> = {
  direct(value, context) {
    return numberArg(value, context.counter);
  },
  inside(value) {
    if (value.kind === 'number') return value.value;
    return value.kind === 'error' ? value : 'skip';
  },
};

const SHIFT = 500;
const UP = 2 ** SHIFT;
const DOWN = 2 ** -SHIFT;

/**
 * A product as a mantissa and a power of two. Each factor and the mantissa stay between 2^-500
 * and 2^500 before each multiplication, so no step leaves the double range or loses bits to a
 * subnormal; a power of two scales a double exactly. The power is an integer that each factor
 * moves by at most 1000, and the factors are bounded by the step cap of the run.
 */
export class Product {
  private mantissa = 1;
  private power = 0;
  count = 0;

  multiply(n: number): void {
    this.count += 1;
    let f = n;
    // The largest and smallest doubles require two shifts each.
    if (!Number.isFinite(f)) throw Error('non-finite product input');
    while (Math.abs(f) >= UP) {
      f *= DOWN;
      this.power += SHIFT;
    }
    while (f !== 0 && Math.abs(f) < DOWN) {
      f *= UP;
      this.power -= SHIFT;
    }
    this.mantissa *= f;
    const m = Math.abs(this.mantissa);
    if (m !== 0 && m >= UP) {
      this.mantissa *= DOWN;
      this.power += SHIFT;
    } else if (m !== 0 && m < DOWN) {
      this.mantissa *= UP;
      this.power -= SHIFT;
    }
  }

  /** The product as one double: past the double range it is not finite; below it, 0. The caller
   * decides the result of no factor. */
  value(): number {
    if (this.count === 0) return 0;
    let m = this.mantissa;
    if (m === 0) return 0;
    let p = this.power;
    // The magnitude of the mantissa is below 2^500, so a power past 1600 is past the range, and
    // one below -1700 is below the smallest subnormal.
    if (p > 1600) return m * Number.POSITIVE_INFINITY;
    if (p < -1700) return 0 * m;
    while (p > 0) {
      const s = Math.min(p, SHIFT);
      m *= 2 ** s;
      p -= s;
    }
    while (p < 0) {
      const s = Math.max(p, -SHIFT);
      m *= 2 ** s;
      p -= s;
    }
    return m;
  }
}

/** PRODUCT and SUMSQ, by folded name. */
export function listEntries(): ReadonlyMap<string, FunctionEntry> {
  return new Map<string, FunctionEntry>([
    [
      'PRODUCT',
      inOrder(1, Number.POSITIVE_INFINITY, MANY, (context) => {
        const product = new Product();
        return {
          take: (value) => scanArg(value, context, LIST_NUMBERS, (n) => product.multiply(n)),
          value: () =>
            product.count === 0
              ? unsupported('function-not-calculated', 'PRODUCT')
              : numberResult(product.value()),
        };
      }),
    ],
    [
      'SUMSQ',
      inOrder(1, Number.POSITIVE_INFINITY, MANY, (context) => {
        let sum = 0;
        return {
          take: (value) =>
            scanArg(value, context, LIST_NUMBERS, (n) => {
              sum += n * n;
            }),
          value: () => numberResult(sum),
        };
      }),
    ],
  ]);
}
