/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual writer calculations with saved and reopened results.
// The tests cover these cases only. No signature is certified.
import type { EvidenceRecord } from '../types';
import { reviewed } from './reviewed';

export const WRITER_ENCODING: readonly EvidenceRecord[] = Object.freeze([
  ...reviewed(
    'packages/server/src/workbook-calculation/__tests__/writer-encoding.test.ts',
    'cd37dcd35296c0ea279a6b0cb0a5a740aeca3a3352b7b6667c8d31902cb99c6a',
    [
      [
        'DBCS',
        'ordinary',
        'The DBCS function widens letters and punctuation while retaining spaces',
      ],
      ['DBCS', 'boundary', 'The DBCS function keeps full width and supplementary characters'],
      [
        'DBCS',
        'ordinary',
        'The DBCS function combines a half width syllable with its voicing mark',
      ],
      ['DBCS', 'save', 'The DBCS function keeps accents and unrelated compatibility characters'],
      ['DBCS', 'coercion', 'The DBCS function widens a cell number after converting it to text'],
      ['DBCS', 'error', 'The DBCS function keeps an input error'],
      [
        'ENCODEURL',
        'ordinary',
        'The ENCODEURL function encodes delimiters and spaces as uppercase octets',
      ],
      ['ENCODEURL', 'boundary', 'The ENCODEURL function leaves unreserved characters intact'],
      [
        'ENCODEURL',
        'ordinary',
        'The ENCODEURL function uses each byte of a supplementary character',
      ],
      ['ENCODEURL', 'save', 'The ENCODEURL function encodes a percent sign exactly once per call'],
      ['ENCODEURL', 'coercion', 'The ENCODEURL function converts a negative number to text'],
      ['ENCODEURL', 'error', 'The ENCODEURL function passes a missing value through'],
      ['FILTERXML', 'ordinary', 'The FILTERXML function selects one child value by attribute'],
      ['FILTERXML', 'ordinary', 'The FILTERXML function selects the final attribute'],
      ['FILTERXML', 'boundary', 'The FILTERXML function keeps the first sibling in each parent'],
      ['FILTERXML', 'save', 'The FILTERXML function decodes escaped leaf text once'],
      [
        'FILTERXML',
        'array-or-reference',
        'The FILTERXML function supplies all matches in document order',
      ],
      [
        'FILTERXML',
        'array-or-reference',
        'The FILTERXML function keeps nested matches in document order',
      ],
      ['FILTERXML', 'boundary', 'The FILTERXML function does not allocate a missing sibling'],
      ['FILTERXML', 'error', 'The FILTERXML function reports malformed XML'],
      ['FILTERXML', 'error', 'The FILTERXML function refuses entity declarations before selection'],
      ['FILTERXML', 'error', 'The FILTERXML function keeps an argument error'],
    ]
  ),
]);
