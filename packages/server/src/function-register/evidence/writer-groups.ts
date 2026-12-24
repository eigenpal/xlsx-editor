/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual writer calculations with saved and reopened results.
// The tests cover these cases only. No signature is certified.
import type { EvidenceRecord } from '../types';
import { reviewed } from './reviewed';

export const WRITER_GROUPS: readonly EvidenceRecord[] = Object.freeze([
  ...reviewed(
    'packages/server/src/workbook-calculation/__tests__/writer-groups.test.ts',
    'cdb7424feb5f897ac29c5e6e63594b0cde7da26807e41e8e318c1220ed420ac5',
    [
      [
        'GROUPBY',
        'array-or-reference',
        'The GROUPBY function sums recorded amounts and includes a later entry',
      ],
      [
        'GROUPBY',
        'boundary',
        'The GROUPBY function keeps missing amounts distinct from zero for other callbacks',
      ],
      [
        'PIVOTBY',
        'boundary',
        'The PIVOTBY function sums an existing group with no recorded amounts to zero',
      ],
      ['GROUPBY', 'ordinary', 'The GROUPBY function sorts the text keys in ascending order'],
      ['GROUPBY', 'ordinary', 'The GROUPBY function groups nonadjacent values'],
      [
        'GROUPBY',
        'ordinary',
        'The GROUPBY function preserves the first spelling of each case independent label',
      ],
      [
        'GROUPBY',
        'ordinary',
        'The GROUPBY function sorts by decreasing aggregate before the grand total',
      ],
      ['GROUPBY', 'array-or-reference', 'The GROUPBY function counts just the chosen records'],
      ['GROUPBY', 'ordinary', 'The GROUPBY function places a grand total first'],
      [
        'GROUPBY',
        'ordinary',
        'The GROUPBY function calculates the total from source rows before averaging',
      ],
      ['GROUPBY', 'ordinary', 'The GROUPBY function uses the median of the current group'],
      ['GROUPBY', 'ordinary', 'The GROUPBY function selects minimum amounts'],
      ['GROUPBY', 'ordinary', 'The GROUPBY function selects maximum amounts'],
      ['GROUPBY', 'ordinary', 'The GROUPBY function counts text amounts'],
      ['GROUPBY', 'ordinary', 'The GROUPBY function multiplies input numbers'],
      ['GROUPBY', 'ordinary', 'The GROUPBY function sums squares of the selected group'],
      ['GROUPBY', 'ordinary', 'The GROUPBY function uses a one argument function for the spread'],
      ['GROUPBY', 'ordinary', 'The GROUPBY function passes all amounts to a second parameter'],
      ['GROUPBY', 'ordinary', 'The GROUPBY function uses an explicit percentage denominator'],
      ['GROUPBY', 'save', 'The GROUPBY function uses the first amount to recognize a label row'],
      ['GROUPBY', 'ordinary', 'The GROUPBY function returns field labels when requested'],
      [
        'GROUPBY',
        'ordinary',
        'The GROUPBY function accumulates multiple amount columns independently',
      ],
      [
        'GROUPBY',
        'array-or-reference',
        'The GROUPBY function keeps a two field group distinct from another with the same first key',
      ],
      [
        'GROUPBY',
        'boundary',
        'The GROUPBY function retains different types for numeric and text keys',
      ],
      ['GROUPBY', 'error', 'The GROUPBY function retains cell errors in an affected group'],
      ['GROUPBY', 'error', 'The GROUPBY function rejects a mismatched row count'],
      ['GROUPBY', 'error', 'The GROUPBY function rejects a short mask'],
      ['GROUPBY', 'error', 'The GROUPBY function rejects an invalid sorting key'],
      [
        'GROUPBY',
        'array-or-reference',
        'The GROUPBY function uses source cell values in a typed callback',
      ],
      [
        'PIVOTBY',
        'ordinary',
        'The PIVOTBY function puts the sorted column fields in the first row',
      ],
      ['PIVOTBY', 'ordinary', 'The PIVOTBY function orders text row labels'],
      ['PIVOTBY', 'ordinary', 'The PIVOTBY function selects one row and column intersection'],
      ['PIVOTBY', 'ordinary', 'The PIVOTBY function aggregates repeated intersections'],
      ['PIVOTBY', 'boundary', 'The PIVOTBY function keeps empty intersections as empty text'],
      ['PIVOTBY', 'save', 'The PIVOTBY function puts the grand total below the final groups'],
      ['PIVOTBY', 'ordinary', 'The PIVOTBY function allows a total before the first column group'],
      [
        'PIVOTBY',
        'ordinary',
        'The PIVOTBY function returns a column aggregate when row totals come first',
      ],
      ['PIVOTBY', 'ordinary', 'The PIVOTBY function orders groups by decreasing row amounts'],
      ['PIVOTBY', 'ordinary', 'The PIVOTBY function orders column labels in reverse'],
      [
        'PIVOTBY',
        'array-or-reference',
        'The PIVOTBY function uses the filtered rows for all totals',
      ],
      ['PIVOTBY', 'ordinary', 'The PIVOTBY function uses the column denominator by default'],
      ['PIVOTBY', 'ordinary', 'The PIVOTBY function uses the row denominator when requested'],
      ['PIVOTBY', 'ordinary', 'The PIVOTBY function uses a grand denominator when requested'],
      ['PIVOTBY', 'save', 'The PIVOTBY function applies an inline callback to an intersection'],
      ['PIVOTBY', 'error', 'The PIVOTBY function propagates a filter error'],
      ['PIVOTBY', 'error', 'The PIVOTBY function rejects a column field of another length'],
      ['PIVOTBY', 'error', 'The PIVOTBY function rejects a column sort beyond the table'],
    ]
  ),
]);
