/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Ordinary functions that can read a large range or build a large result. A small call runs in
// its normal place. A large one waits until the small formulas have their results, and can then
// use all the steps that remain (`work-allowance.ts`). A name that the function table does not
// have adds nothing, so each set of functions can use the same lists.

/**
 * Searches that can stop at the first match, so the size of the range does not give the work:
 * ECMA-376 Part 1, 18.17.7.143, 18.17.7.202, 18.17.7.204 and 18.17.7.343, and two extensions.
 */
export const SEARCH_CALLS: ReadonlySet<string> = new Set([
  'HLOOKUP',
  'LOOKUP',
  'MATCH',
  'VLOOKUP',
  'XLOOKUP',
  'XMATCH',
]);

/** Calls that read all their cells, such as ECMA-376 Part 1, 18.17.7.134, 18.17.7.190 and 18.17.7.306. */
export const LIST_CALLS: ReadonlySet<string> = new Set([
  'AGGREGATE',
  'AND',
  'ARRAYTOTEXT',
  'AVERAGE',
  'AVERAGEA',
  'CHOOSECOLS',
  'CHOOSEROWS',
  'CONCAT',
  'COUNT',
  'COUNTA',
  'COUNTBLANK',
  'DROP',
  'EXPAND',
  'FILTER',
  'GCD',
  'HSTACK',
  'IMPRODUCT',
  'IMSUM',
  'LCM',
  'MAX',
  'MAXA',
  'MIN',
  'MINA',
  'MULTINOMIAL',
  'MUNIT',
  'NETWORKDAYS',
  'NETWORKDAYS.INTL',
  'OR',
  'PERCENTOF',
  'PRODUCT',
  'REPT',
  'SEQUENCE',
  'SERIESSUM',
  'SUBTOTAL',
  'SUM',
  'SUMPRODUCT',
  'SUMSQ',
  'SUMX2MY2',
  'SUMX2PY2',
  'SUMXMY2',
  'TAKE',
  'TEXTJOIN',
  'TOCOL',
  'TOROW',
  'TRIMRANGE',
  'VSTACK',
  'WORKDAY',
  'WORKDAY.INTL',
  'WRAPCOLS',
  'WRAPROWS',
  'XOR',
]);

/** The totals that depend only on the values of one range, so one pass can use each again. */
export const TOTAL_CALLS: ReadonlySet<string> = new Set([
  'AVERAGE',
  'COUNT',
  'COUNTA',
  'MAX',
  'MIN',
  'SUM',
]);

/** Whether an early stage can postpone a formula with this call. */
export const isMeasured = (name: string) => SEARCH_CALLS.has(name) || LIST_CALLS.has(name);
