/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual writer calculations with a saved and reopened result. Refusals give no evidence.
// These cases have no reviewed signature or mode. They can support partial status only.
import type { EvidenceRecord } from '../types';
import { reviewed } from './reviewed';

export const WRITER_MATRIX: readonly EvidenceRecord[] = Object.freeze([
  ...reviewed(
    'packages/server/src/workbook-calculation/__tests__/writer-matrix.test.ts',
    'f08532b9cd47d799cdf5e0c372016fc8589218dba881061963174448ddb6108d',
    [
      ['MDETERM', 'ordinary', 'The MDETERM function calculates a square matrix'],
      ['MDETERM', 'boundary', 'The MDETERM function keeps a large single value'],
      ['MDETERM', 'boundary', 'The MDETERM function retains the product across exponents'],
      ['MDETERM', 'boundary', 'The MDETERM function preserves the row exchange sign'],
      ['MDETERM', 'boundary', 'The MDETERM function keeps the difference between large products'],
      ['MDETERM', 'error', 'The MDETERM function detects a rectangular input'],
      ['MDETERM', 'array-or-reference', 'The MDETERM function reads a block of cells'],
      ['MDETERM', 'save', 'The MDETERM function saves a zero for dependent rows'],
      ['MDETERM', 'coercion', 'The MDETERM function keeps one number as a single element'],
      ['MINVERSE', 'ordinary', 'The MINVERSE function reads one element of the inverse'],
      [
        'MINVERSE',
        'boundary',
        'The MINVERSE function can return the exact inverse of adjacent numbers',
      ],
      [
        'MINVERSE',
        'boundary',
        'The MINVERSE function preserves the leading entry after cancellation',
      ],
      ['MINVERSE', 'error', 'The MINVERSE function detects two rows and one column'],
      [
        'MINVERSE',
        'array-or-reference',
        'The MINVERSE function combines an input range and a row selector',
      ],
      ['MINVERSE', 'save', 'The MINVERSE function writes the reciprocal of one entry'],
      ['MINVERSE', 'coercion', 'The MINVERSE function accepts one numeric value'],
      ['MMULT', 'save', 'MMULT saves the sum of a large integral product'],
      [
        'MMULT',
        'array-or-reference',
        'MMULT saves one selected amount from a large integral product',
      ],
      ['MMULT', 'ordinary', 'The MMULT function multiplies rectangular inputs'],
      ['MMULT', 'boundary', 'The MMULT function sums products beyond the numeric range'],
      ['MMULT', 'boundary', 'The MMULT function counts the sum of two subnormal products'],
      ['MMULT', 'error', 'The MMULT function detects incompatible dimensions'],
      ['MMULT', 'array-or-reference', 'The MMULT function uses numeric cells as the left operand'],
      ['MMULT', 'save', 'The MMULT function writes the result of an inverse product'],
      ['MMULT', 'coercion', 'The MMULT function accepts scalar factors'],
      ['TRANSPOSE', 'ordinary', 'The TRANSPOSE function turns columns into rows'],
      ['TRANSPOSE', 'boundary', 'The TRANSPOSE function preserves the last row of a rectangle'],
      ['TRANSPOSE', 'error', 'The TRANSPOSE function preserves an error at its new position'],
      ['TRANSPOSE', 'array-or-reference', 'The TRANSPOSE function retains text from a range'],
      ['TRANSPOSE', 'save', 'The TRANSPOSE function saves a logical value as a logical value'],
      ['TRANSPOSE', 'coercion', 'The TRANSPOSE function accepts one value as a single element'],
    ]
  ),
]);
