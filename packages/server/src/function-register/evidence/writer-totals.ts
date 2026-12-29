/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual writer calculations with a saved and reopened result. Refusals give no evidence.
// These cases have no reviewed signature or mode. They can support partial status only.
import type { EvidenceRecord } from '../types';
import { reviewed } from './reviewed';

export const WRITER_TOTALS: readonly EvidenceRecord[] = Object.freeze([
  ...reviewed(
    'packages/server/src/workbook-calculation/__tests__/writer-totals.test.ts',
    '2059cff4dbe2e6b2972ca14c29687e524e58c59898aa1c9b48e2419f580a5b9e',
    [
      [
        'SUBTOTAL',
        'ordinary',
        'The SUBTOTAL function uses selector 1 on a range with a hidden row',
      ],
      [
        'SUBTOTAL',
        'ordinary',
        'The SUBTOTAL function uses selector 2 on a range with a hidden row',
      ],
      [
        'SUBTOTAL',
        'ordinary',
        'The SUBTOTAL function uses selector 3 on a range with a hidden row',
      ],
      [
        'SUBTOTAL',
        'ordinary',
        'The SUBTOTAL function uses selector 4 on a range with a hidden row',
      ],
      [
        'SUBTOTAL',
        'ordinary',
        'The SUBTOTAL function uses selector 5 on a range with a hidden row',
      ],
      [
        'SUBTOTAL',
        'ordinary',
        'The SUBTOTAL function uses selector 6 on a range with a hidden row',
      ],
      [
        'SUBTOTAL',
        'ordinary',
        'The SUBTOTAL function uses selector 7 on a range with a hidden row',
      ],
      [
        'SUBTOTAL',
        'ordinary',
        'The SUBTOTAL function uses selector 8 on a range with a hidden row',
      ],
      [
        'SUBTOTAL',
        'ordinary',
        'The SUBTOTAL function uses selector 9 on a range with a hidden row',
      ],
      [
        'SUBTOTAL',
        'ordinary',
        'The SUBTOTAL function uses selector 10 on a range with a hidden row',
      ],
      [
        'SUBTOTAL',
        'ordinary',
        'The SUBTOTAL function uses selector 11 on a range with a hidden row',
      ],
      [
        'SUBTOTAL',
        'ordinary',
        'The SUBTOTAL function uses selector 101 on a range with a hidden row',
      ],
      [
        'SUBTOTAL',
        'ordinary',
        'The SUBTOTAL function uses selector 102 on a range with a hidden row',
      ],
      [
        'SUBTOTAL',
        'ordinary',
        'The SUBTOTAL function uses selector 103 on a range with a hidden row',
      ],
      [
        'SUBTOTAL',
        'ordinary',
        'The SUBTOTAL function uses selector 104 on a range with a hidden row',
      ],
      [
        'SUBTOTAL',
        'ordinary',
        'The SUBTOTAL function uses selector 105 on a range with a hidden row',
      ],
      [
        'SUBTOTAL',
        'ordinary',
        'The SUBTOTAL function uses selector 106 on a range with a hidden row',
      ],
      [
        'SUBTOTAL',
        'ordinary',
        'The SUBTOTAL function uses selector 107 on a range with a hidden row',
      ],
      [
        'SUBTOTAL',
        'ordinary',
        'The SUBTOTAL function uses selector 108 on a range with a hidden row',
      ],
      [
        'SUBTOTAL',
        'ordinary',
        'The SUBTOTAL function uses selector 109 on a range with a hidden row',
      ],
      [
        'SUBTOTAL',
        'ordinary',
        'The SUBTOTAL function uses selector 110 on a range with a hidden row',
      ],
      [
        'SUBTOTAL',
        'ordinary',
        'The SUBTOTAL function uses selector 111 on a range with a hidden row',
      ],
      [
        'AGGREGATE',
        'ordinary',
        'The AGGREGATE function uses selector 1 on a range with a hidden row',
      ],
      [
        'AGGREGATE',
        'ordinary',
        'The AGGREGATE function uses selector 2 on a range with a hidden row',
      ],
      [
        'AGGREGATE',
        'ordinary',
        'The AGGREGATE function uses selector 3 on a range with a hidden row',
      ],
      [
        'AGGREGATE',
        'ordinary',
        'The AGGREGATE function uses selector 4 on a range with a hidden row',
      ],
      [
        'AGGREGATE',
        'ordinary',
        'The AGGREGATE function uses selector 5 on a range with a hidden row',
      ],
      [
        'AGGREGATE',
        'ordinary',
        'The AGGREGATE function uses selector 6 on a range with a hidden row',
      ],
      [
        'AGGREGATE',
        'ordinary',
        'The AGGREGATE function uses selector 7 on a range with a hidden row',
      ],
      [
        'AGGREGATE',
        'ordinary',
        'The AGGREGATE function uses selector 8 on a range with a hidden row',
      ],
      [
        'AGGREGATE',
        'ordinary',
        'The AGGREGATE function uses selector 9 on a range with a hidden row',
      ],
      [
        'AGGREGATE',
        'ordinary',
        'The AGGREGATE function uses selector 10 on a range with a hidden row',
      ],
      [
        'AGGREGATE',
        'ordinary',
        'The AGGREGATE function uses selector 11 on a range with a hidden row',
      ],
      [
        'AGGREGATE',
        'ordinary',
        'The AGGREGATE function uses selector 12 on a range with a hidden row',
      ],
      [
        'AGGREGATE',
        'ordinary',
        'The AGGREGATE function uses selector 13 on a range with a hidden row',
      ],
      [
        'AGGREGATE',
        'ordinary',
        'The AGGREGATE function uses selector 14 on a range with a hidden row',
      ],
      [
        'AGGREGATE',
        'ordinary',
        'The AGGREGATE function uses selector 15 on a range with a hidden row',
      ],
      [
        'AGGREGATE',
        'ordinary',
        'The AGGREGATE function uses selector 16 on a range with a hidden row',
      ],
      [
        'AGGREGATE',
        'ordinary',
        'The AGGREGATE function uses selector 17 on a range with a hidden row',
      ],
      [
        'AGGREGATE',
        'ordinary',
        'The AGGREGATE function uses selector 18 on a range with a hidden row',
      ],
      [
        'AGGREGATE',
        'ordinary',
        'The AGGREGATE function uses selector 19 on a range with a hidden row',
      ],
      [
        'AGGREGATE',
        'error',
        'The AGGREGATE function uses option 0 with nested totals and an error',
      ],
      [
        'AGGREGATE',
        'error',
        'The AGGREGATE function uses option 1 with nested totals and an error',
      ],
      [
        'AGGREGATE',
        'boundary',
        'The AGGREGATE function uses option 2 with nested totals and an error',
      ],
      [
        'AGGREGATE',
        'boundary',
        'The AGGREGATE function uses option 3 with nested totals and an error',
      ],
      [
        'AGGREGATE',
        'error',
        'The AGGREGATE function uses option 4 with nested totals and an error',
      ],
      [
        'AGGREGATE',
        'error',
        'The AGGREGATE function uses option 5 with nested totals and an error',
      ],
      [
        'AGGREGATE',
        'boundary',
        'The AGGREGATE function uses option 6 with nested totals and an error',
      ],
      [
        'AGGREGATE',
        'boundary',
        'The AGGREGATE function uses option 7 with nested totals and an error',
      ],
      ['SUBTOTAL', 'boundary', 'The SUBTOTAL function omits nested subtotals'],
      ['AGGREGATE', 'boundary', 'The AGGREGATE function omits both kinds of nested totals'],
      ['AGGREGATE', 'boundary', 'The AGGREGATE function keeps nested totals and omits hidden rows'],
      [
        'SUBTOTAL',
        'error',
        'The SUBTOTAL function returns a numeric error for an unknown selector',
      ],
    ]
  ),
]);
