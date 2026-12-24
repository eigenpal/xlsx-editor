/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual writer calculations with saved and reopened results.
// The tests cover these cases only. No signature is certified.
import type { EvidenceRecord } from '../types';
import { reviewed } from './reviewed';

export const WRITER_CURRENCY: readonly EvidenceRecord[] = Object.freeze([
  ...reviewed(
    'packages/server/src/workbook-calculation/__tests__/writer-currency.test.ts',
    '6bdea4b94cb5be0ef5c35656bb1f1dd82639beec00401fe4efc4f0bd59f8afae',
    [
      [
        'EUROCONVERT',
        'ordinary',
        'The EUROCONVERT function converts at the fixed rate and rounds the result',
      ],
      [
        'EUROCONVERT',
        'ordinary',
        'The EUROCONVERT function rounds intermediate euros to three significant digits',
      ],
      [
        'EUROCONVERT',
        'ordinary',
        'The EUROCONVERT function rounds the intermediate euros before rounding the final value',
      ],
      [
        'EUROCONVERT',
        'ordinary',
        'The EUROCONVERT function applies the target rate to the rounded intermediate amount',
      ],
      [
        'EUROCONVERT',
        'boundary',
        'The EUROCONVERT function retains an unchanged negative amount including its fractional part',
      ],
      ['EUROCONVERT', 'boundary', 'The EUROCONVERT function keeps a small intermediate exponent'],
      ['EUROCONVERT', 'boundary', 'The EUROCONVERT function keeps three digits in a large amount'],
      ['EUROCONVERT', 'boundary', 'The EUROCONVERT function retains zero for zero input'],
      [
        'EUROCONVERT',
        'ordinary',
        'The EUROCONVERT function uses the full intermediate amount when the option is absent',
      ],
      [
        'EUROCONVERT',
        'ordinary',
        'The EUROCONVERT function keeps the full rate when the source is already euros',
      ],
      [
        'EUROCONVERT',
        'coercion',
        'The EUROCONVERT function accepts mixed case codes with an omitted fourth argument',
      ],
      [
        'EUROCONVERT',
        'array-or-reference',
        'The EUROCONVERT function converts the value from a referenced cell',
      ],
      [
        'EUROCONVERT',
        'save',
        'The EUROCONVERT function uses an imported prefix and rounds a negative tie',
      ],
      ['EUROCONVERT', 'error', 'The EUROCONVERT function rejects an unrecognized code'],
      ['EUROCONVERT', 'error', 'The EUROCONVERT function requires exact codes including length'],
      [
        'EUROCONVERT',
        'error',
        'The EUROCONVERT function rejects an intermediate precision below three',
      ],
      ['EUROCONVERT', 'error', 'The EUROCONVERT function requires an integral precision'],
      ['EUROCONVERT', 'error', 'The EUROCONVERT function propagates the first cell error'],
      ['EUROCONVERT', 'error', 'The EUROCONVERT function rejects an overflow'],
      ['EUROCONVERT', 'ordinary', 'The EUROCONVERT function retains the full BEF rate'],
      ['EUROCONVERT', 'ordinary', 'The EUROCONVERT function retains the full LUF rate'],
      ['EUROCONVERT', 'ordinary', 'The EUROCONVERT function retains the full DEM rate'],
      ['EUROCONVERT', 'ordinary', 'The EUROCONVERT function retains the full ESP rate'],
      ['EUROCONVERT', 'ordinary', 'The EUROCONVERT function retains the full FRF rate'],
      ['EUROCONVERT', 'ordinary', 'The EUROCONVERT function retains the full IEP rate'],
      ['EUROCONVERT', 'ordinary', 'The EUROCONVERT function retains the full ITL rate'],
      ['EUROCONVERT', 'ordinary', 'The EUROCONVERT function retains the full NLG rate'],
      ['EUROCONVERT', 'ordinary', 'The EUROCONVERT function retains the full ATS rate'],
      ['EUROCONVERT', 'ordinary', 'The EUROCONVERT function retains the full PTE rate'],
      ['EUROCONVERT', 'ordinary', 'The EUROCONVERT function retains the full FIM rate'],
      ['EUROCONVERT', 'ordinary', 'The EUROCONVERT function retains the full GRD rate'],
      ['EUROCONVERT', 'ordinary', 'The EUROCONVERT function retains the full SIT rate'],
    ]
  ),
]);
