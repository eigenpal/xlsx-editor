/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// SERIESSUM (ECMA-376 Part 1, 18.17.7.288) of the arithmetic family (server-workbook-calculation
// task 4.3): the sum of a(i) * x^(n + (i-1)m) over the coefficients a, in order.
//
// - input-value, initial-power and step each take one number (`args.ts`). An unsupported argument
//   stops the call first, then the leftmost error argument, as for each call of this family.
// - Coefficients. An array gives its items row by row. A reference of one area gives its existing
//   cells in sheet order, one step each (`range-reads.ts`): the position of a cell in the area,
//   row by row, is its term. Numbers are terms; text and empty cells are skipped. 18.17.7.288
//   does not say whether a skipped value keeps its term, so a number after a skipped position
//   refuses the call. A logical value, a reference of several areas, and a coefficients argument
//   that is no array or reference have no evidence and refuse the call too. An error stops it.
// - An input-value of 0 with a term power of 0 or less has no consistent evidence: the call is
//   refused. Each term is a double power (18.17.5.4): a term or a sum that is not finite is #NUM!.
//
// The work is one step for each value that the coefficients give: no loop or allocation takes its
// size from a value.
import { numberResult, type Stop } from '../../../formula/formula-values';
import { eager, type FunctionEntry } from '../../functions/table';
import { numbersOf, refuse, stopOf } from './args';

/** Keep a representable term even when the power alone falls outside the normal range. */
function scaledTerm(coefficient: number, x: number, power: number): number {
  const factor = x ** power;
  if (Number.isNaN(factor)) return NaN;
  if (coefficient === 0) return 0;
  if (Number.isFinite(factor) && Math.abs(factor) >= 2 ** -1022) return coefficient * factor;
  // Each intermediate product stays between the coefficient and the result
  // in magnitude. Split the magnitude only, so odd powers keep their sign.
  const part = Math.abs(x) ** (power / 4);
  const product = coefficient * part * part * part * part;
  return x < 0 && power % 2 !== 0 ? -product : product;
}

/** The entry of SERIESSUM. */
export const SERIESSUM: FunctionEntry = eager(
  4,
  4,
  (index) => (index === 3 ? 'many' : 'one'),
  (args, context) => {
    // An unsupported argument first, then the leftmost error, as for an operator (design D3).
    const first = stopOf(args);
    if (first) return first;
    const head = numbersOf(args.slice(0, 3), context);
    if (!Array.isArray(head)) return head;
    const [x, n, m] = head as [number, number, number];
    const coefficients = args[3]!;
    if (
      coefficients === null ||
      (coefficients.kind !== 'array' && coefficients.kind !== 'reference')
    )
      return refuse('SERIESSUM');
    let top = 0;
    let left = 0;
    let width = coefficients.kind === 'array' ? coefficients.cols : 0;
    if (coefficients.kind === 'reference') {
      if (coefficients.areas.length !== 1) return refuse('SERIESSUM');
      const area = coefficients.areas[0]!;
      top = area.top;
      left = area.left;
      width = area.right - area.left + 1;
    }
    let sum = 0;
    let next = 0;
    let gap = false;
    let stop: Stop | undefined;
    const unsupported = context.values(coefficients, (value, row, col) => {
      const term = (row - top) * width + (col - left);
      if (term < next) stop = refuse('SERIESSUM');
      else if (value.kind === 'error') stop = value;
      else if (value.kind === 'boolean') stop = refuse('SERIESSUM');
      else if (value.kind === 'number') {
        const power = n + term * m;
        if (term > next || gap || (x === 0 && power <= 0)) stop = refuse('SERIESSUM');
        else sum += scaledTerm(value.value, x, power);
      } else gap = true;
      next = term + 1;
      return stop === undefined;
    });
    return unsupported ?? stop ?? numberResult(sum);
  }
);
