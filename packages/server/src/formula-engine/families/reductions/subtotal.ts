/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// SUBTOTAL (ECMA-376 Part 1, 18.17.7.305): a function number and references.
//
// - The function number takes one value and converts to a number (`numberArg`). Only 1 to 11
//   (hidden rows included) and 101 to 111 (hidden rows excluded) name a function; any other
//   integer is #NUM!, as the subclause states ("if function-number does not have one of the
//   values specified above, #NUM! is returned"). No committed evidence decides whether a
//   fraction is truncated first: the call is not calculated.
// - Each later argument is a reference. An array or a value written directly has no committed
//   evidence: the call is not calculated. An error or an unsupported argument stops the call.
// - Which cells count needs facts about the sheet that a value does not carry: whether the row of
//   a cell is hidden (`x:row/@hidden`, `CT_Row`, 18.3.1.73), whether a filter left it out of its
//   result (`x:autoFilter`, `CT_AutoFilter`, 18.3.1.2), and whether the cell holds a SUBTOTAL call.
//   The caller gives them through `SubtotalCells`, once for each existing cell that the read
//   reaches, by its sheet, row and column. With no reader, or with a reader that gives no valid
//   answer for a cell, the call is not calculated: a guess could count a hidden value.
// - A cell whose row a filter left out never counts, "regardless of which function-number value is
//   used". A cell of a hidden row counts for 1 to 11 only. A cell that holds a SUBTOTAL call never
//   counts ("that call shall be ignored to avoid double counting"). Only rows matter: a hidden
//   column changes nothing ("hiding a column does not affect the subtotal").
// - The value of each function follows its own subclause, over the numbers of the references:
//   AVERAGE (18.17.7.18), COUNT (18.17.7.52), COUNTA (18.17.7.53), MAX (18.17.7.205), MIN
//   (18.17.7.212), PRODUCT (18.17.7.261) and SUM (18.17.7.306) take numbers, and an error stops
//   all but COUNT and COUNTA; COUNTA counts each value that is not empty. STDEV (18.17.7.299),
//   STDEVP (18.17.7.301), VAR (18.17.7.338) and VARP (18.17.7.340) ignore errors, as their
//   subclauses state. SUM and AVERAGE add as the functions do (`total.ts`); the spreads keep exact
//   sums and squared sums in one pass. A sample of at most one value (STDEV, VAR) or of none
//   (STDEVP, VARP) is #DIV/0!; an AVERAGE of none is #DIV/0!; MAX and MIN of none are 0, and a
//   SUM of none is 0. A PRODUCT of none is not calculated, as in `lists.ts`.
import {
  errorValue,
  numberResult,
  type OperandValue,
  type Stop,
} from '../../../formula/formula-values';
import type { Reference, StackValue } from '../../evaluate';
import type { SheetId } from '../../source';
import { inOrder, numberArg, type ArgumentKind, type FunctionEntry } from '../../functions/table';
import { CalculationStopped, CapReached } from '../../engine-limits';
import { Product } from './lists';
import { Moments } from './binary';
import { Total } from './total';
import { notCalculated } from './positions';

/** The facts of one existing input cell that SUBTOTAL needs. */
export interface SubtotalCell {
  /** `visible`; `hidden` by the row; or `filtered`: a filter left the row out of its result. */
  readonly row: 'visible' | 'hidden' | 'filtered';
  /** The cell holds a formula with a SUBTOTAL call. */
  readonly subtotal: boolean;
}

/**
 * The facts of the existing cell at (sheet, row, col), or undefined when the caller cannot give
 * them. Called once for each existing cell of each read; it must keep no state between calls.
 */
export type SubtotalCells = (sheet: SheetId, row: number, col: number) => SubtotalCell | undefined;

const ROWS = ['visible', 'hidden', 'filtered'];

/** The facts of one cell, checked, or null when they are absent or not valid. */
function factsOf(
  cells: SubtotalCells,
  sheet: SheetId,
  row: number,
  col: number
): SubtotalCell | null {
  try {
    const facts = cells(sheet, row, col);
    if (typeof facts !== 'object' || facts === null) return null;
    const { row: state, subtotal } = facts;
    if (!ROWS.includes(state as string) || typeof subtotal !== 'boolean') return null;
    return { row: state, subtotal };
  } catch (cause) {
    if (cause instanceof CalculationStopped || cause instanceof CapReached) throw cause;
    return null;
  }
}

type Code = 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10 | 11;

/** The values that one function takes: number, count, or skip; or the error that stops it. */
function rule(code: Code, value: OperandValue): number | 'count' | 'skip' | Stop {
  if (code === 3) return value.kind === 'empty' ? 'skip' : 'count';
  if (value.kind === 'number') return value.value;
  // COUNT and the four spread functions skip errors; the others stop at one.
  if (
    value.kind === 'error' &&
    code !== 2 &&
    code !== 7 &&
    code !== 8 &&
    code !== 10 &&
    code !== 11
  )
    return value;
  return 'skip';
}

/** SUBTOTAL with the cell facts of `cells`, or none. */
export function subtotalEntry(provided?: SubtotalCells): FunctionEntry {
  const kind = (index: number): ArgumentKind => (index === 0 ? 'one' : 'many');
  return inOrder(2, Number.POSITIVE_INFINITY, kind, (context) => {
    let code: Code | undefined;
    let hiddenOut = false;
    const source = context.rowFacts;
    const cells: SubtotalCells | undefined =
      provided ??
      (source &&
        ((sheet, row, col) => {
          const state = source.rowState(sheet, row, hiddenOut);
          const total = source.totalCall(sheet, row, col);
          if (state === undefined || total === undefined) return undefined;
          return { row: state, subtotal: total === 'subtotal' };
        }));
    let count = 0;
    const total = new Total();
    const moments = new Moments();
    let low = Number.POSITIVE_INFINITY;
    let high = Number.NEGATIVE_INFINITY;
    const product = new Product();

    /** Each counted value of one reference, or what stops the call. */
    const scan = (
      ref: Reference,
      visit: (value: OperandValue) => Stop | undefined
    ): Stop | undefined => {
      if (cells === undefined) return notCalculated('SUBTOTAL');
      let stop: Stop | undefined;
      const unsupported = context.values(ref, (value, row, col) => {
        const facts = factsOf(cells, ref.sheet, row, col);
        if (facts === null) {
          stop = notCalculated('SUBTOTAL');
          return false;
        }
        if (facts.subtotal || facts.row === 'filtered' || (facts.row === 'hidden' && hiddenOut))
          return true;
        stop = visit(value);
        return stop === undefined;
      });
      return unsupported ?? stop;
    };

    const take = (arg: StackValue | null, index: number): Stop | undefined => {
      if (arg === null) return notCalculated('SUBTOTAL');
      if (index === 0) {
        if (arg.kind === 'reference' || arg.kind === 'array') return notCalculated('SUBTOTAL');
        const n = numberArg(arg, context.counter);
        if (typeof n !== 'number') return n;
        if (!Number.isInteger(n)) return notCalculated('SUBTOTAL');
        if (!((n >= 1 && n <= 11) || (n >= 101 && n <= 111))) return errorValue('#NUM!');
        hiddenOut = n > 100;
        code = (hiddenOut ? n - 100 : n) as Code;
        return undefined;
      }
      if (arg.kind === 'error' || arg.kind === 'unsupported') return arg;
      if (arg.kind !== 'reference') return notCalculated('SUBTOTAL');
      const c = code!;
      const spread = c === 7 || c === 8 || c === 10 || c === 11;
      return scan(arg, (value) => {
        const v = rule(c, value);
        if (typeof v === 'object') return v;
        if (v === 'skip') return undefined;
        count += 1;
        if (v === 'count') return undefined;
        if (spread) {
          context.counter.step();
          moments.add(v, true);
        }
        if (c === 1 || c === 9) total.add(v);
        if (v < low) low = v;
        if (v > high) high = v;
        if (c === 6) product.multiply(v);
        return undefined;
      });
    };

    let index = 0;
    return {
      take: (value) => take(value, index++),
      value: () => result(code!, { count, total, moments, low, high, product }),
    };
  });
}

/** The value of the function `code` over what the reads counted. */
function result(
  code: Code,
  totals: {
    readonly count: number;
    readonly total: Total;
    readonly moments: Moments;
    readonly low: number;
    readonly high: number;
    readonly product: Product;
  }
): StackValue {
  const { count, total, moments, low, high, product } = totals;
  switch (code) {
    case 1:
      return count === 0 ? errorValue('#DIV/0!') : numberResult(total.mean());
    case 2:
    case 3:
      return numberResult(count);
    case 4:
      return numberResult(count === 0 ? 0 : high);
    case 5:
      return numberResult(count === 0 ? 0 : low);
    case 6:
      return count === 0 ? notCalculated('SUBTOTAL') : numberResult(product.value());
    case 9:
      return numberResult(total.sum);
    default: {
      const sample = code === 7 || code === 10;
      if (count === 0 || (sample && count === 1)) return errorValue('#DIV/0!');
      return numberResult(moments.spread(sample, code === 7 || code === 8));
    }
  }
}
