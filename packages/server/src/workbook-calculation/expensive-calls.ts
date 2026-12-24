/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The writer functions whose work can grow much faster than the formula that calls them.
// Each one reads a range several times, compares each cell, keeps an exact sum, or repeats a
// solver over its inputs. Such a call can be refused alone (`work-allowance.ts`). Do not add
// a function that reads each cell once, such as SUM, or one with fixed work, such as PMT.
//
// Each group belongs to the change that adds its functions to the writer.

/** ECMA-376 Part 1, 18.17.7.20, 18.17.7.21, 18.17.7.55, 18.17.7.56, 18.17.7.307, 18.17.7.308. */
export const CONDITIONAL_CALLS: readonly string[] = [
  'AVERAGEIF',
  'AVERAGEIFS',
  'COUNTIF',
  'COUNTIFS',
  'SUMIF',
  'SUMIFS',
];

/** Totals over the matching records of a list, such as ECMA-376 Part 1, 18.17.7.77. */
export const RECORD_CALLS: readonly string[] = [
  'DAVERAGE',
  'DCOUNT',
  'DCOUNTA',
  'DGET',
  'DMAX',
  'DMIN',
  'DPRODUCT',
  'DSTDEV',
  'DSTDEVP',
  'DSUM',
  'DVAR',
  'DVARP',
];
