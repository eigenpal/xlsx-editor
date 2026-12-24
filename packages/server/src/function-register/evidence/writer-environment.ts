/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual writer calculations with saved and reopened results.
// The tests cover these cases only. No signature is certified.
import type { EvidenceRecord } from '../types';
import { reviewed } from './reviewed';

export const WRITER_ENVIRONMENT: readonly EvidenceRecord[] = Object.freeze([
  ...reviewed(
    'packages/server/src/workbook-calculation/__tests__/writer-environment.test.ts',
    '7d1515b75106229b24daf081d078e8da17405611efe18ebd81811ecd32196b62',
    [
      ['CELL', 'ordinary', 'The CELL function reports the absolute reference of its own cell'],
      ['CELL', 'ordinary', 'The CELL function reports the last column number'],
      ['CELL', 'ordinary', 'The CELL function reports the last row number'],
      ['CELL', 'ordinary', 'The CELL function takes contents from the upper left cell'],
      ['CELL', 'ordinary', 'The CELL function returns zero for absent contents'],
      ['CELL', 'ordinary', 'The CELL function identifies a blank'],
      ['CELL', 'ordinary', 'The CELL function identifies a text constant'],
      ['CELL', 'ordinary', 'The CELL function distinguishes calculated text from a text constant'],
      ['CELL', 'ordinary', 'The CELL function classifies a stored error as a value'],
      ['CELL', 'error', 'The CELL function propagates a referenced error for contents'],
      ['CELL', 'error', 'The CELL function propagates a category error'],
      ['CELL', 'error', 'The CELL function requires a reference for a location'],
      ['INFO', 'ordinary', 'The INFO function reads the validated calculation mode'],
      ['INFO', 'error', 'The INFO function rejects an unknown category'],
      ['INFO', 'error', 'The INFO function returns an error from the category'],
      [
        'PHONETIC',
        'ordinary',
        'The PHONETIC function reads contiguous annotations from the upper left position',
      ],
      [
        'PHONETIC',
        'ordinary',
        'The PHONETIC function reads a pronunciation across two styled runs',
      ],
      ['PHONETIC', 'error', 'The PHONETIC function propagates an input error'],
    ]
  ),
]);
