/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The one comparison check of the conditional functions, HLOOKUP and LOOKUP: two numbers that have
// two orders.
//
// The doubles of 0.1+0.2 and 0.3 differ, but both numbers are 0.3 at 15 significant digits. ECMA-376
// Part 1, 18.17.5.2 gives the precision of a number, and no subclause says how a criterion or a
// lookup compares two such numbers. The committed case `Doubles!A2` of `fixtures/calculated.json`
// holds TRUE for `0.1+0.2=0.3`, where the doubles give FALSE. Design D3 of `workbook-formulas` names
// that difference `double-arithmetic` for the `=` operator. A total or a selected row can hide it,
// so these functions refuse a comparison whose result depends on the reading.
import { decimal15 } from './integer-part';

/**
 * Whether two numbers differ as doubles and are equal at 15 significant digits. Their order is
 * then not decided. In every other case both readings give the same order, because rounding to 15
 * digits never reverses two numbers.
 */
export function undecidedOrder(a: number, b: number): boolean {
  if (a === b) return false;
  // Two numbers with the same 15 digits are at most one unit of the 15th digit apart, which is at
  // most 1e-14 of either one. This check avoids the decimal text of almost every pair.
  if (Math.abs(a - b) > 2e-14 * Math.max(Math.abs(a), Math.abs(b))) return false;
  return decimal15(a) === decimal15(b);
}
