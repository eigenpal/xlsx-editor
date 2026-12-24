/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual writer calculations with saved and reopened results.
// The tests cover these cases only. No signature is certified.
import type { EvidenceRecord } from '../types';
import { reviewed } from './reviewed';

export const WRITER_BINDINGS: readonly EvidenceRecord[] = Object.freeze([
  ...reviewed(
    'packages/server/src/workbook-calculation/__tests__/writer-bindings.test.ts',
    'c0272bebc749c2312c109a3d86c7f2c4ee0981c9636b6d749ae17f993ecb668b',
    [
      ['LET', 'ordinary', 'The LET function uses an earlier variable in the next assignment'],
      ['LET', 'ordinary', 'The LET function shadows only after reading an initializer'],
      ['LET', 'ordinary', 'The LET function retains case insensitive local names'],
      ['LET', 'ordinary', 'The LET function accepts stored parameter prefixes'],
      ['LET', 'ordinary', 'The LET function retains a full block for two distinct consumers'],
      ['LET', 'ordinary', 'The LET function captures the values available at definition time'],
      ['LET', 'error', 'The LET function keeps a calculation error from its final expression'],
      ['LAMBDA', 'ordinary', 'The LAMBDA function applies its immediate argument list'],
      ['LAMBDA', 'ordinary', 'The LAMBDA function keeps the stored spelling of private parameters'],
      ['LAMBDA', 'ordinary', 'The LAMBDA function evaluates the argument in the calling scope'],
      ['LAMBDA', 'ordinary', 'The LAMBDA function can receive another function as a parameter'],
      ['LAMBDA', 'ordinary', 'The LAMBDA function calls its local name with a smaller argument'],
      ['LAMBDA', 'ordinary', 'The LAMBDA function accepts an empty argument list for a constant'],
      ['LAMBDA', 'error', 'The LAMBDA function rejects an extra argument'],
      ['ISOMITTED', 'ordinary', 'The ISOMITTED function distinguishes an empty slot from zero'],
      ['ISOMITTED', 'ordinary', 'The ISOMITTED function recognizes an omitted first parameter'],
      ['ISOMITTED', 'ordinary', 'The ISOMITTED function can select a default in the function body'],
      ['MAP', 'ordinary', 'The MAP function combines matching positions from two arrays'],
      ['MAP', 'ordinary', 'The MAP function takes its local function from a previous declaration'],
      ['MAP', 'ordinary', 'The MAP function passes each cell in a worksheet range'],
      ['MAP', 'ordinary', 'The MAP function uses an outer value in every invocation'],
      ['MAP', 'ordinary', 'The MAP function reads both stored function prefixes'],
      ['MAP', 'error', 'The MAP function reports inputs of different sizes'],
      ['MAP', 'error', 'The MAP function retains a division error in one output item'],
      [
        'BYCOL',
        'ordinary',
        'The BYCOL function passes complete columns to the largest value calculation',
      ],
      ['BYCOL', 'ordinary', 'The BYCOL function retains worksheet range positions for each column'],
      [
        'BYROW',
        'ordinary',
        'The BYROW function passes complete rows to the largest value calculation',
      ],
      ['BYROW', 'ordinary', 'The BYROW function skips text inside a row sum'],
      [
        'MAKEARRAY',
        'ordinary',
        'The MAKEARRAY function supplies one based row and column positions',
      ],
      [
        'MAKEARRAY',
        'ordinary',
        'The MAKEARRAY function counts the diagonal of a rectangular block',
      ],
      ['MAKEARRAY', 'error', 'The MAKEARRAY function refuses a rectangle with zero rows'],
      ['REDUCE', 'ordinary', 'The REDUCE function starts with the supplied accumulator'],
      ['REDUCE', 'ordinary', 'The REDUCE function computes a product over a range'],
      ['SCAN', 'ordinary', 'The SCAN function returns the accumulator after each addition'],
      [
        'SCAN',
        'ordinary',
        'The SCAN function takes the first position when the accumulator is absent',
      ],
      ['SCAN', 'ordinary', 'The SCAN function counts positions in row order'],
      [
        'SCAN',
        'ordinary',
        'The SCAN function retains all products through the last worksheet value',
      ],
    ]
  ),
]);
