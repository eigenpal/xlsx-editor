/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual writer calculations with saved and reopened results.
// The tests cover these cases only. No signature is certified.
import type { EvidenceRecord } from '../types';
import { reviewed } from './reviewed';

export const WRITER_FORECAST: readonly EvidenceRecord[] = Object.freeze([
  ...reviewed(
    'packages/server/src/workbook-calculation/__tests__/writer-forecast.test.ts',
    '3f1e9b0343a78541b9138a0b77129f3f13b89af31a9910fbb75d82b2def2d366',
    [
      ['FORECAST.ETS', 'ordinary', 'The FORECAST.ETS function projects a linear series one step'],
      [
        'FORECAST.ETS',
        'array-or-reference',
        'The FORECAST.ETS function keeps unsorted observations paired with their dates',
      ],
      ['FORECAST.ETS', 'ordinary', 'The FORECAST.ETS function keeps a negative constant series'],
      [
        'FORECAST.ETS',
        'ordinary',
        'The FORECAST.ETS function supports several full steps in the future',
      ],
      [
        'FORECAST.ETS',
        'ordinary',
        'The FORECAST.ETS function recognizes a repeating sequence with drift',
      ],
      [
        'FORECAST.ETS',
        'ordinary',
        'The FORECAST.ETS function uses the specified seasonal phase after the next cycle',
      ],
      [
        'FORECAST.ETS',
        'ordinary',
        'The FORECAST.ETS function can interpolate a single internal gap',
      ],
      ['FORECAST.ETS', 'ordinary', 'The FORECAST.ETS function uses zero for a gap when requested'],
      [
        'FORECAST.ETS',
        'ordinary',
        'The FORECAST.ETS function uses an explicit mean for duplicate times',
      ],
      [
        'FORECAST.ETS',
        'ordinary',
        'The FORECAST.ETS function adds repeated observations before projecting',
      ],
      [
        'FORECAST.ETS',
        'ordinary',
        'The FORECAST.ETS function retains the lower repeated value for a minimum',
      ],
      [
        'FORECAST.ETS',
        'ordinary',
        'The FORECAST.ETS function retains the upper repeated value for a maximum',
      ],
      [
        'FORECAST.ETS',
        'ordinary',
        'The FORECAST.ETS function selects the middle of three repeated values',
      ],
      ['FORECAST.ETS', 'ordinary', 'The FORECAST.ETS function counts observations in each period'],
      ['FORECAST.ETS', 'ordinary', 'The FORECAST.ETS function counts all nonempty values'],
      [
        'FORECAST.ETS',
        'array-or-reference',
        'The FORECAST.ETS function uses referenced numeric observations',
      ],
      [
        'FORECAST.ETS',
        'boundary',
        'The FORECAST.ETS function projects a fractional step on a regular scale',
      ],
      [
        'FORECAST.ETS',
        'save',
        'The FORECAST.ETS function handles unequal month lengths for matching month ends',
      ],
      [
        'FORECAST.ETS',
        'boundary',
        'The FORECAST.ETS function returns the last observation at its date',
      ],
      [
        'FORECAST.ETS',
        'error',
        'The FORECAST.ETS function rejects a target before the final observation',
      ],
      [
        'FORECAST.ETS',
        'error',
        'The FORECAST.ETS function rejects more than thirty percent missing data',
      ],
      ['FORECAST.ETS', 'error', 'The FORECAST.ETS function rejects a missing observation pair'],
      ['FORECAST.ETS', 'error', 'The FORECAST.ETS function rejects irregular positions'],
      ['FORECAST.ETS', 'error', 'The FORECAST.ETS function rejects excessive seasonal periods'],
      ['FORECAST.ETS', 'error', 'The FORECAST.ETS function rejects fractional periods'],
      ['FORECAST.ETS', 'error', 'The FORECAST.ETS function rejects an unknown fill mode'],
      ['FORECAST.ETS', 'error', 'The FORECAST.ETS function rejects unknown aggregation methods'],
      ['FORECAST.ETS', 'error', 'The FORECAST.ETS function retains the first error in the amounts'],
      [
        'FORECAST.ETS.SEASONALITY',
        'ordinary',
        'The FORECAST.ETS.SEASONALITY function detects the period of a repeated pattern',
      ],
      [
        'FORECAST.ETS.SEASONALITY',
        'ordinary',
        'The FORECAST.ETS.SEASONALITY function detects a period after removing drift',
      ],
      [
        'FORECAST.ETS.SEASONALITY',
        'boundary',
        'The FORECAST.ETS.SEASONALITY function finds no cycle in a straight line',
      ],
      [
        'FORECAST.ETS.SEASONALITY',
        'ordinary',
        'The FORECAST.ETS.SEASONALITY function recognizes a constant signal',
      ],
      [
        'FORECAST.ETS.SEASONALITY',
        'save',
        'The FORECAST.ETS.SEASONALITY function checks the order after sorting',
      ],
      [
        'FORECAST.ETS.SEASONALITY',
        'error',
        'The FORECAST.ETS.SEASONALITY function rejects unequal lengths',
      ],
      [
        'FORECAST.ETS.SEASONALITY',
        'error',
        'The FORECAST.ETS.SEASONALITY function rejects a zero width timeline',
      ],
      [
        'FORECAST.ETS.SEASONALITY',
        'error',
        'The FORECAST.ETS.SEASONALITY function propagates a timeline error',
      ],
      [
        'FORECAST.ETS.CONFINT',
        'ordinary',
        'The FORECAST.ETS.CONFINT function returns zero radius for exact linear observations',
      ],
      [
        'FORECAST.ETS.CONFINT',
        'ordinary',
        'The FORECAST.ETS.CONFINT function returns zero radius for a repeated signal',
      ],
      [
        'FORECAST.ETS.CONFINT',
        'save',
        'The FORECAST.ETS.CONFINT function accepts a custom confidence level with explicit missing options',
      ],
      [
        'FORECAST.ETS.CONFINT',
        'error',
        'The FORECAST.ETS.CONFINT function rejects a confidence level of zero',
      ],
      [
        'FORECAST.ETS.CONFINT',
        'error',
        'The FORECAST.ETS.CONFINT function rejects a confidence level of one',
      ],
      [
        'FORECAST.ETS.CONFINT',
        'error',
        'The FORECAST.ETS.CONFINT function rejects a confidence level above one',
      ],
      [
        'FORECAST.ETS.CONFINT',
        'error',
        'The FORECAST.ETS.CONFINT function propagates missing data errors',
      ],
      [
        'FORECAST.ETS.STAT',
        'ordinary',
        'The FORECAST.ETS.STAT function measures the interval between consecutive observations',
      ],
      ['FORECAST.ETS.STAT', 'save', 'The FORECAST.ETS.STAT function reports a fractional interval'],
      [
        'FORECAST.ETS.STAT',
        'ordinary',
        'The FORECAST.ETS.STAT function reports no seasonal coefficient without a cycle',
      ],
      [
        'FORECAST.ETS.STAT',
        'ordinary',
        'The FORECAST.ETS.STAT function measures an exact scaled error',
      ],
      [
        'FORECAST.ETS.STAT',
        'ordinary',
        'The FORECAST.ETS.STAT function measures an exact proportional error',
      ],
      [
        'FORECAST.ETS.STAT',
        'ordinary',
        'The FORECAST.ETS.STAT function measures an exact mean absolute error',
      ],
      [
        'FORECAST.ETS.STAT',
        'ordinary',
        'The FORECAST.ETS.STAT function measures an exact root mean square error',
      ],
      [
        'FORECAST.ETS.STAT',
        'error',
        'The FORECAST.ETS.STAT function rejects a missing statistic number',
      ],
      [
        'FORECAST.ETS.STAT',
        'error',
        'The FORECAST.ETS.STAT function rejects an out of range statistic number',
      ],
      [
        'FORECAST.ETS.STAT',
        'error',
        'The FORECAST.ETS.STAT function rejects a fractional statistic number',
      ],
    ]
  ),
]);
