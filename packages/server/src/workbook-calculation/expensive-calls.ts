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

/** Sample statistics and fitted lines, such as ECMA-376 Part 1, 18.17.7.299 and 18.17.7.195. */
export const SAMPLE_CALLS: readonly string[] = [
  'AVEDEV',
  'CORREL',
  'COVAR',
  'COVARIANCE.P',
  'COVARIANCE.S',
  'DEVSQ',
  'FORECAST',
  'FORECAST.LINEAR',
  'FREQUENCY',
  'GEOMEAN',
  'GROWTH',
  'HARMEAN',
  'INTERCEPT',
  'KURT',
  'LINEST',
  'LOGEST',
  'PEARSON',
  'PROB',
  'RSQ',
  'SKEW',
  'SKEW.P',
  'SLOPE',
  'STDEV',
  'STDEV.P',
  'STDEV.S',
  'STDEVA',
  'STDEVP',
  'STDEVPA',
  'STEYX',
  'TREND',
  'TRIMMEAN',
  'VAR',
  'VAR.P',
  'VAR.S',
  'VARA',
  'VARP',
  'VARPA',
];

/** ECMA-376 Part 1, 18.17.7.207, 18.17.7.215, 18.17.7.217 and 18.17.7.327. */
export const MATRIX_CALLS: readonly string[] = ['MDETERM', 'MINVERSE', 'MMULT', 'TRANSPOSE'];

/**
 * Lists of payments and coupons, ECMA-376 Part 1, 18.17.7.130, 18.17.7.173, 18.17.7.216,
 * 18.17.7.236, 18.17.7.349, 18.17.7.350, 18.17.7.101, 18.17.7.208, 18.17.7.241 to 18.17.7.244,
 * 18.17.7.257 and 18.17.7.353.
 */
export const PAYMENT_CALLS: readonly string[] = [
  'DURATION',
  'FVSCHEDULE',
  'IRR',
  'MDURATION',
  'MIRR',
  'NPV',
  'ODDFPRICE',
  'ODDFYIELD',
  'ODDLPRICE',
  'ODDLYIELD',
  'PRICE',
  'XIRR',
  'XNPV',
  'YIELD',
];

/** Ordered samples and sample tests. Each keeps, sorts or compares the whole sample. */
export const ORDERED_CALLS: readonly string[] = [
  'CHISQ.TEST',
  'CHITEST',
  'F.TEST',
  'FTEST',
  'LARGE',
  'MEDIAN',
  'MODE',
  'MODE.MULT',
  'MODE.SNGL',
  'PERCENTILE',
  'PERCENTILE.EXC',
  'PERCENTILE.INC',
  'PERCENTRANK',
  'PERCENTRANK.EXC',
  'PERCENTRANK.INC',
  'QUARTILE',
  'QUARTILE.EXC',
  'QUARTILE.INC',
  'RANK',
  'RANK.AVG',
  'RANK.EQ',
  'SMALL',
  'T.TEST',
  'TTEST',
  'Z.TEST',
  'ZTEST',
];

/** Extensions that sort a whole array or fit a model to it. */
export const ARRAY_CALLS: readonly string[] = [
  'FORECAST.ETS',
  'FORECAST.ETS.CONFINT',
  'FORECAST.ETS.SEASONALITY',
  'FORECAST.ETS.STAT',
  'SORT',
  'SORTBY',
  'UNIQUE',
];

/** Extensions of the conditional totals. */
export const EXTREME_CALLS: readonly string[] = ['MAXIFS', 'MINIFS'];
