/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual writer calculations with saved and reopened results.
// The tests cover these cases only. No signature is certified.
import type { EvidenceRecord } from '../types';
import { reviewed } from './reviewed';

export const WRITER_RANDOM: readonly EvidenceRecord[] = Object.freeze([
  ...reviewed(
    'packages/server/src/workbook-calculation/__tests__/writer-random.test.ts',
    '891dec3a57b932e2aec345607ffcd01ce1387aae9bad2996577560c11a8dd608',
    [
      ['RAND', 'ordinary', 'The RAND function returns a real value below one'],
      ['RAND', 'ordinary', 'The RAND function gives separate draws to two sites in a cell'],
      ['RANDBETWEEN', 'ordinary', 'The RANDBETWEEN function includes a negative lower bound'],
      ['RANDBETWEEN', 'ordinary', 'The RANDBETWEEN function returns the only available integer'],
      ['RANDBETWEEN', 'error', 'The RANDBETWEEN function reports a reversed interval'],
      ['RANDARRAY', 'ordinary', 'The RANDARRAY function uses one row and one column by default'],
      [
        'RANDARRAY',
        'ordinary',
        'The RANDARRAY function keeps a single integer in the requested interval',
      ],
      ['RANDARRAY', 'ordinary', 'The RANDARRAY function passes twelve integer draws to a sum'],
      [
        'RANDARRAY',
        'ordinary',
        'The RANDARRAY function uses one row when only the column count is given',
      ],
      ['RANDARRAY', 'ordinary', 'The RANDARRAY function keeps both endpoints of a binary interval'],
      ['RANDARRAY', 'ordinary', 'The RANDARRAY function passes distinct rows to an indexed reader'],
      [
        'RANDARRAY',
        'ordinary',
        'The RANDARRAY function gives the consumer every requested position',
      ],
      ['RANDARRAY', 'error', 'The RANDARRAY function reports reversed bounds in an array consumer'],
    ]
  ),
]);
