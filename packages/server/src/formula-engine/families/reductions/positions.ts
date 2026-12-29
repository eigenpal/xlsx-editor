/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The positional reductions: SUMPRODUCT (ECMA-376 Part 1, 18.17.7.309),
// SUMX2MY2 (18.17.7.311), SUMX2PY2 (18.17.7.312) and SUMXMY2 (18.17.7.313). Each pairs the
// elements at the same position of several arrays or references.
//
// - An argument is an array constant or a reference of one area. A value written directly, and a
//   reference of several areas, have no committed evidence: the call is not calculated
//   (`function-not-calculated`). An error or an unsupported argument stops the call and is its
//   value, and no later argument is evaluated.
// - Only the numeric elements are kept: a reference reads its existing cells only, one step each,
//   and a position with no number is absent. So the work and the memory depend on the cells that
//   exist, never on the size of the area: the map of one argument holds at most one entry for
//   each step that the read counted. Pairing costs one step for each added factor.
// - SUMPRODUCT: "An array element that is not numeric is treated as if it contained 0", so a
//   position contributes only when every argument has a number there. "If the array arguments do
//   not have the same dimensions, #NUM! is returned": the subclause states the value. The
//   products round as PRODUCT does and add as SUM does (`total.ts`), so SUMPRODUCT of one range
//   equals SUM, and SUMPRODUCT of several equals SUM over a column of their products.
// - SUMX2MY2, SUMX2PY2, SUMXMY2: "If an argument contains text, logical values, or empty cells,
//   those elements shall be ignored", and the formula takes corresponding elements, so a pair
//   counts only when both elements are numbers. When the two arguments have a different number
//   of values the subclause leaves the value unspecified: the call is not calculated. The same
//   count in another shape has no evidence either. The subclause example of SUMX2MY2 that states
//   55 is a defect of the document: its own formula gives -55. These three round once at the end,
//   so a difference of two large squares keeps its last digits.
// - An error inside an array or a reference has no evidence for these functions (the subclauses
//   name only non-numeric elements and text, logical values and empty cells): the call is not
//   calculated, never guessed.
// - The sum goes in the order of the first argument: row by row, as its read gives it. A result
//   that is not finite is #NUM! (18.17.5.4).
import { errorValue, numberResult, unsupported, type Stop } from '../../../formula/formula-values';
import { coefficient, productSum } from './binary';
import { Product } from './lists';
import type { StackValue } from '../../evaluate';
import {
  inOrder,
  MANY,
  type FunctionArg,
  type FunctionContext,
  type FunctionEntry,
} from '../../functions/table';

/** The call is not calculated: no committed evidence for this input. */
export const notCalculated = (name: string) => unsupported('function-not-calculated', name);

/** The rows, the columns and the first cell of an array or of a reference of one area. */
interface Shape {
  readonly rows: number;
  readonly cols: number;
  readonly top: number;
  readonly left: number;
}

/** The numbers of one argument by their position in it, row by row. */
type Numbers = Map<number, number>;

/** The shape of an argument, or null when it is no array and no reference of one area. */
function shapeOf(arg: StackValue): Shape | null {
  if (arg.kind === 'array') return { rows: arg.rows, cols: arg.cols, top: 0, left: 0 };
  if (arg.kind !== 'reference' || arg.areas.length !== 1) return null;
  const a = arg.areas[0]!;
  return { rows: a.bottom - a.top + 1, cols: a.right - a.left + 1, top: a.top, left: a.left };
}

/**
 * The numbers of one argument, by position, or what stops the call: an error or an unsupported
 * argument, an unsupported cell, or `notCalculated` for an input without evidence.
 */
function readArgument(
  name: string,
  arg: FunctionArg,
  context: FunctionContext
): { readonly shape: Shape; readonly numbers: Numbers } | Stop {
  if (arg === null) return notCalculated(name);
  if (arg.kind === 'error' || arg.kind === 'unsupported') return arg;
  const shape = shapeOf(arg);
  if (shape === null) return notCalculated(name);
  const numbers: Numbers = new Map();
  let refused = false;
  const stop = context.values(arg, (value, row, col) => {
    if (value.kind === 'number')
      numbers.set((row - shape.top) * shape.cols + (col - shape.left), value.value);
    else if (value.kind === 'error') {
      refused = true;
      return false;
    }
    return true;
  });
  if (stop !== undefined) return stop;
  if (refused) return notCalculated(name);
  return { shape, numbers };
}

/** SUMPRODUCT: the sum of the products at the positions where every argument has a number. */
function sumProduct(): FunctionEntry {
  return inOrder(1, Number.POSITIVE_INFINITY, MANY, (context) => {
    const lists: Numbers[] = [];
    let first: Shape | undefined;
    return {
      take(value) {
        const read = readArgument('SUMPRODUCT', value, context);
        if ('kind' in read) return read;
        if (first === undefined) first = read.shape;
        else if (read.shape.rows !== first.rows || read.shape.cols !== first.cols)
          return errorValue('#NUM!');
        lists.push(read.numbers);
        return undefined;
      },
      value() {
        const [head, ...rest] = lists;
        let sum = 0;
        for (const [at, x] of head!) {
          const product = new Product();
          product.multiply(x);
          let present = true;
          for (const list of rest) {
            context.counter.step();
            const y = list.get(at);
            if (y === undefined) {
              present = false;
              break;
            }
            product.multiply(y);
          }
          if (present) sum += product.value();
        }
        return numberResult(sum);
      },
    };
  });
}

/** A two-array sum over the pairs where both elements are numbers. */
function pairSum(name: string, term: (x: bigint, y: bigint) => bigint): FunctionEntry {
  return inOrder(2, 2, MANY, (context) => {
    const reads: { readonly shape: Shape; readonly numbers: Numbers }[] = [];
    return {
      take(value) {
        const read = readArgument(name, value, context);
        if ('kind' in read) return read;
        const x = reads[0];
        if (
          x !== undefined &&
          (x.shape.rows !== read.shape.rows || x.shape.cols !== read.shape.cols)
        )
          return notCalculated(name);
        reads.push(read);
        return undefined;
      },
      value() {
        const [x, y] = reads;
        let sum = 0n;
        for (const [at, a] of x!.numbers) {
          context.counter.step();
          const b = y!.numbers.get(at);
          if (b !== undefined) sum += term(coefficient(a), coefficient(b));
        }
        return numberResult(productSum(sum));
      },
    };
  });
}

/** SUMPRODUCT, SUMX2MY2, SUMX2PY2 and SUMXMY2, by folded name. */
export function positionEntries(): ReadonlyMap<string, FunctionEntry> {
  return new Map<string, FunctionEntry>([
    ['SUMPRODUCT', sumProduct()],
    ['SUMX2MY2', pairSum('SUMX2MY2', (x, y) => x * x - y * y)],
    ['SUMX2PY2', pairSum('SUMX2PY2', (x, y) => x * x + y * y)],
    ['SUMXMY2', pairSum('SUMXMY2', (x, y) => (x - y) * (x - y))],
  ]);
}
