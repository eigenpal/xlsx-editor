/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual writer calculations with a saved and reopened result. Refusals give no evidence.
// These cases have no reviewed signature or mode. They can support partial status only.
import type { EvidenceRecord } from '../types';
import { reviewed } from './reviewed';

export const WRITER_ARRAYS: readonly EvidenceRecord[] = Object.freeze([
  ...reviewed(
    'packages/server/src/workbook-calculation/__tests__/writer-array-history.test.ts',
    '00b6e9982902458cc597d82c7a2817fb78ff872746e6dd9f33c0d2443b6e1d17',
    [
      [
        'SORT',
        'ordinary',
        'The SORT function keeps its indexed result current through the edit history',
      ],
      [
        'SORTBY',
        'ordinary',
        'The SORTBY function keeps its indexed result current through the edit history',
      ],
      ['SORT', 'boundary', 'The SORT function keeps input order after an edit creates a tie'],
      ['SORTBY', 'boundary', 'The SORTBY function keeps input order after an edit creates a tie'],
      [
        'UNIQUE',
        'ordinary',
        'The UNIQUE function keeps its indexed result current through the edit history',
      ],
      [
        'FILTER',
        'ordinary',
        'The FILTER function keeps its indexed result current through the edit history',
      ],
      [
        'TRIMRANGE',
        'ordinary',
        'The TRIMRANGE function keeps its indexed result current through the edit history',
      ],
      [
        'CHOOSECOLS',
        'ordinary',
        'The CHOOSECOLS function keeps its indexed result current through the edit history',
      ],
      [
        'CHOOSEROWS',
        'ordinary',
        'The CHOOSEROWS function keeps its indexed result current through the edit history',
      ],
      [
        'DROP',
        'ordinary',
        'The DROP function keeps its indexed result current through the edit history',
      ],
      [
        'EXPAND',
        'ordinary',
        'The EXPAND function keeps its indexed result current through the edit history',
      ],
      [
        'HSTACK',
        'ordinary',
        'The HSTACK function keeps its indexed result current through the edit history',
      ],
      [
        'SEQUENCE',
        'ordinary',
        'The SEQUENCE function keeps its indexed result current through the edit history',
      ],
      [
        'TAKE',
        'ordinary',
        'The TAKE function keeps its indexed result current through the edit history',
      ],
      [
        'TOCOL',
        'ordinary',
        'The TOCOL function keeps its indexed result current through the edit history',
      ],
      [
        'TOROW',
        'ordinary',
        'The TOROW function keeps its indexed result current through the edit history',
      ],
      [
        'VSTACK',
        'ordinary',
        'The VSTACK function keeps its indexed result current through the edit history',
      ],
      [
        'WRAPCOLS',
        'ordinary',
        'The WRAPCOLS function keeps its indexed result current through the edit history',
      ],
      [
        'WRAPROWS',
        'ordinary',
        'The WRAPROWS function keeps its indexed result current through the edit history',
      ],
      [
        'MUNIT',
        'ordinary',
        'The MUNIT function follows a change to the size of an identity matrix',
      ],
    ]
  ),
  ...reviewed(
    'packages/server/src/workbook-calculation/__tests__/writer-array-positions.test.ts',
    '11368f2062266f2249e9cd4a788bcc2a23d8516cb0f3dddc121acb447e4cbdbd',
    [
      [
        'CHOOSECOLS',
        'array-or-reference',
        'The CHOOSECOLS function returns row 1 and column 1 after a rebuild',
      ],
      [
        'CHOOSECOLS',
        'array-or-reference',
        'The CHOOSECOLS function returns row 1 and column 2 after a rebuild',
      ],
      [
        'CHOOSECOLS',
        'array-or-reference',
        'The CHOOSECOLS function returns row 2 and column 1 after a rebuild',
      ],
      [
        'CHOOSECOLS',
        'array-or-reference',
        'The CHOOSECOLS function returns row 2 and column 2 after a rebuild',
      ],
      [
        'CHOOSEROWS',
        'array-or-reference',
        'The CHOOSEROWS function returns row 1 and column 1 after a rebuild',
      ],
      [
        'CHOOSEROWS',
        'array-or-reference',
        'The CHOOSEROWS function returns row 1 and column 2 after a rebuild',
      ],
      [
        'CHOOSEROWS',
        'array-or-reference',
        'The CHOOSEROWS function returns row 2 and column 1 after a rebuild',
      ],
      [
        'CHOOSEROWS',
        'array-or-reference',
        'The CHOOSEROWS function returns row 2 and column 2 after a rebuild',
      ],
      [
        'DROP',
        'array-or-reference',
        'The DROP function returns row 1 and column 1 after a rebuild',
      ],
      [
        'DROP',
        'array-or-reference',
        'The DROP function returns row 1 and column 2 after a rebuild',
      ],
      [
        'DROP',
        'array-or-reference',
        'The DROP function returns row 2 and column 1 after a rebuild',
      ],
      [
        'DROP',
        'array-or-reference',
        'The DROP function returns row 2 and column 2 after a rebuild',
      ],
      [
        'EXPAND',
        'array-or-reference',
        'The EXPAND function returns row 1 and column 1 after a rebuild',
      ],
      [
        'EXPAND',
        'array-or-reference',
        'The EXPAND function returns row 1 and column 2 after a rebuild',
      ],
      [
        'EXPAND',
        'array-or-reference',
        'The EXPAND function returns row 2 and column 1 after a rebuild',
      ],
      [
        'EXPAND',
        'array-or-reference',
        'The EXPAND function returns row 2 and column 2 after a rebuild',
      ],
      [
        'HSTACK',
        'array-or-reference',
        'The HSTACK function returns row 1 and column 1 after a rebuild',
      ],
      [
        'HSTACK',
        'array-or-reference',
        'The HSTACK function returns row 1 and column 2 after a rebuild',
      ],
      [
        'HSTACK',
        'array-or-reference',
        'The HSTACK function returns row 2 and column 1 after a rebuild',
      ],
      [
        'HSTACK',
        'array-or-reference',
        'The HSTACK function returns row 2 and column 2 after a rebuild',
      ],
      [
        'SEQUENCE',
        'array-or-reference',
        'The SEQUENCE function returns row 1 and column 1 after a rebuild',
      ],
      [
        'SEQUENCE',
        'array-or-reference',
        'The SEQUENCE function returns row 1 and column 2 after a rebuild',
      ],
      [
        'SEQUENCE',
        'array-or-reference',
        'The SEQUENCE function returns row 2 and column 1 after a rebuild',
      ],
      [
        'SEQUENCE',
        'array-or-reference',
        'The SEQUENCE function returns row 2 and column 2 after a rebuild',
      ],
      [
        'TAKE',
        'array-or-reference',
        'The TAKE function returns row 1 and column 1 after a rebuild',
      ],
      [
        'TAKE',
        'array-or-reference',
        'The TAKE function returns row 2 and column 1 after a rebuild',
      ],
      [
        'TOCOL',
        'array-or-reference',
        'The TOCOL function returns row 1 and column 1 after a rebuild',
      ],
      [
        'TOCOL',
        'array-or-reference',
        'The TOCOL function returns row 2 and column 1 after a rebuild',
      ],
      [
        'TOCOL',
        'array-or-reference',
        'The TOCOL function returns row 3 and column 1 after a rebuild',
      ],
      [
        'TOCOL',
        'array-or-reference',
        'The TOCOL function returns row 4 and column 1 after a rebuild',
      ],
      [
        'TOROW',
        'array-or-reference',
        'The TOROW function returns row 1 and column 1 after a rebuild',
      ],
      [
        'TOROW',
        'array-or-reference',
        'The TOROW function returns row 1 and column 2 after a rebuild',
      ],
      [
        'TOROW',
        'array-or-reference',
        'The TOROW function returns row 1 and column 3 after a rebuild',
      ],
      [
        'TOROW',
        'array-or-reference',
        'The TOROW function returns row 1 and column 4 after a rebuild',
      ],
      [
        'TOROW',
        'array-or-reference',
        'The TOROW function returns row 1 and column 5 after a rebuild',
      ],
      [
        'TOROW',
        'array-or-reference',
        'The TOROW function returns row 1 and column 6 after a rebuild',
      ],
      [
        'VSTACK',
        'array-or-reference',
        'The VSTACK function returns row 1 and column 1 after a rebuild',
      ],
      [
        'VSTACK',
        'array-or-reference',
        'The VSTACK function returns row 1 and column 2 after a rebuild',
      ],
      [
        'VSTACK',
        'array-or-reference',
        'The VSTACK function returns row 2 and column 1 after a rebuild',
      ],
      [
        'VSTACK',
        'array-or-reference',
        'The VSTACK function returns row 2 and column 2 after a rebuild',
      ],
      [
        'WRAPCOLS',
        'array-or-reference',
        'The WRAPCOLS function returns row 1 and column 1 after a rebuild',
      ],
      [
        'WRAPCOLS',
        'array-or-reference',
        'The WRAPCOLS function returns row 1 and column 2 after a rebuild',
      ],
      [
        'WRAPCOLS',
        'array-or-reference',
        'The WRAPCOLS function returns row 2 and column 1 after a rebuild',
      ],
      [
        'WRAPCOLS',
        'array-or-reference',
        'The WRAPCOLS function returns row 2 and column 2 after a rebuild',
      ],
      [
        'WRAPROWS',
        'array-or-reference',
        'The WRAPROWS function returns row 1 and column 1 after a rebuild',
      ],
      [
        'WRAPROWS',
        'array-or-reference',
        'The WRAPROWS function returns row 1 and column 2 after a rebuild',
      ],
      [
        'WRAPROWS',
        'array-or-reference',
        'The WRAPROWS function returns row 2 and column 1 after a rebuild',
      ],
      [
        'WRAPROWS',
        'array-or-reference',
        'The WRAPROWS function returns row 2 and column 2 after a rebuild',
      ],
      [
        'FILTER',
        'array-or-reference',
        'The FILTER function returns row 1 and column 1 after a rebuild',
      ],
      [
        'FILTER',
        'array-or-reference',
        'The FILTER function returns row 1 and column 2 after a rebuild',
      ],
      [
        'FILTER',
        'array-or-reference',
        'The FILTER function returns row 2 and column 1 after a rebuild',
      ],
      [
        'FILTER',
        'array-or-reference',
        'The FILTER function returns row 2 and column 2 after a rebuild',
      ],
      [
        'SORT',
        'array-or-reference',
        'The SORT function returns row 1 and column 1 after a rebuild',
      ],
      [
        'SORT',
        'array-or-reference',
        'The SORT function returns row 2 and column 1 after a rebuild',
      ],
      [
        'SORT',
        'array-or-reference',
        'The SORT function returns row 3 and column 1 after a rebuild',
      ],
      [
        'SORTBY',
        'array-or-reference',
        'The SORTBY function returns row 1 and column 1 after a rebuild',
      ],
      [
        'SORTBY',
        'array-or-reference',
        'The SORTBY function returns row 2 and column 1 after a rebuild',
      ],
      [
        'SORTBY',
        'array-or-reference',
        'The SORTBY function returns row 3 and column 1 after a rebuild',
      ],
      [
        'UNIQUE',
        'array-or-reference',
        'The UNIQUE function returns row 1 and column 1 after a rebuild',
      ],
      [
        'UNIQUE',
        'array-or-reference',
        'The UNIQUE function returns row 2 and column 1 after a rebuild',
      ],
      [
        'TRIMRANGE',
        'array-or-reference',
        'The TRIMRANGE function returns row 1 and column 1 after a rebuild',
      ],
      [
        'TRIMRANGE',
        'array-or-reference',
        'The TRIMRANGE function returns row 2 and column 1 after a rebuild',
      ],
      [
        'TRIMRANGE',
        'array-or-reference',
        'The TRIMRANGE function returns row 3 and column 1 after a rebuild',
      ],
      [
        'TRIMRANGE',
        'array-or-reference',
        'The TRIMRANGE function returns row 4 and column 1 after a rebuild',
      ],
      ['FILTER', 'array-or-reference', 'The FILTER function supplies a fallback to a sum'],
    ]
  ),
  ...reviewed(
    'packages/server/src/workbook-calculation/__tests__/writer-array-modes.test.ts',
    '3919c78819c4c6d5bf97e2d4c81da71e9e335e4960924d3af941939ea0954e4c',
    [
      [
        'MUNIT',
        'array-or-reference',
        'The MUNIT function leaves a column unchanged under multiplication',
      ],
      ['MUNIT', 'error', 'The MUNIT function rejects a nonpositive size'],
      ['MUNIT', 'boundary', 'The MUNIT function sets every off diagonal position to zero'],
      ['MUNIT', 'coercion', 'The MUNIT function uses the integer part of its size'],
      ['TAKE', 'boundary', 'The TAKE function keeps every row when selecting the final column'],
      ['DROP', 'boundary', 'The DROP function keeps every row when dropping the first column'],
      ['HSTACK', 'boundary', 'The HSTACK function places a missing result beyond the short column'],
      ['VSTACK', 'boundary', 'The VSTACK function places a missing result beyond the short row'],
      [
        'EXPAND',
        'boundary',
        'The EXPAND function keeps the original width when the column count is omitted',
      ],
      ['EXPAND', 'error', 'The EXPAND function limits a padding error to the added cells'],
      ['SEQUENCE', 'boundary', 'The SEQUENCE function defaults omitted columns and step to one'],
      ['SEQUENCE', 'boundary', 'The SEQUENCE function uses a fractional start and step'],
      ['TOCOL', 'boundary', 'The TOCOL function defaults the ignore mask in column order'],
      ['TOROW', 'boundary', 'The TOROW function defaults the ignore mask in column order'],
      ['WRAPROWS', 'boundary', 'The WRAPROWS function keeps a short input on one row'],
      ['WRAPCOLS', 'error', 'The WRAPCOLS function pads a short final column'],
      ['WRAPROWS', 'error', 'The WRAPROWS function pads a short final row'],
      ['SORT', 'boundary', 'The SORT function retains both stored prefixes'],
      ['FILTER', 'boundary', 'The FILTER function skips a fallback when a line matches'],
    ]
  ),
]);
