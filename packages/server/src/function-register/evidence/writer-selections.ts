/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual writer calculations with a saved and reopened result. Refusals give no evidence.
// These cases have no reviewed signature or mode. They can support partial status only.
import type { EvidenceRecord } from '../types';
import { reviewed } from './reviewed';

export const WRITER_SELECTIONS: readonly EvidenceRecord[] = Object.freeze([
  ...reviewed(
    'packages/server/src/workbook-calculation/__tests__/writer-selection-history.test.ts',
    '7426d309e012e9849d9690f6f0a86bc8745370aca9f35ff951937398e92db86e',
    [
      [
        'MAXIFS',
        'ordinary',
        'The MAXIFS function updates a stored result after an edit and both history operations',
      ],
      [
        'MINIFS',
        'ordinary',
        'The MINIFS function updates a stored result after an edit and both history operations',
      ],
      [
        'XLOOKUP',
        'ordinary',
        'The XLOOKUP function updates a stored result after an edit and both history operations',
      ],
      [
        'XMATCH',
        'ordinary',
        'The XMATCH function updates a stored result after an edit and both history operations',
      ],
      [
        'IFNA',
        'ordinary',
        'The IFNA function updates a stored result after an edit and both history operations',
      ],
      [
        'IFS',
        'ordinary',
        'The IFS function updates a stored result after an edit and both history operations',
      ],
      [
        'SWITCH',
        'ordinary',
        'The SWITCH function updates a stored result after an edit and both history operations',
      ],
      [
        'XOR',
        'ordinary',
        'The XOR function updates a stored result after an edit and both history operations',
      ],
    ]
  ),
  ...reviewed(
    'packages/server/src/workbook-calculation/__tests__/writer-selection-modes.test.ts',
    'ee60203ff98df5adb719065084974d768e05898da749e07ccb44a68bf7766bf7',
    [
      ['IFNA', 'boundary', 'The IFNA function leaves an unused fallback unread'],
      ['IFNA', 'error', 'The IFNA function preserves division by zero'],
      ['IFS', 'boundary', 'The IFS function skips false results and later tests'],
      ['SWITCH', 'boundary', 'The SWITCH function skips unused results and the default'],
      ['SWITCH', 'boundary', 'The SWITCH function returns the default after a miss'],
      ['IFNA', 'array-or-reference', 'The IFNA function selects a fallback range for a sum'],
      ['IFS', 'array-or-reference', 'The IFS function selects one range for a sum'],
      ['SWITCH', 'array-or-reference', 'The SWITCH function selects a matched range for a sum'],
      ['XOR', 'array-or-reference', 'The XOR function tests parity across a column'],
      ['XOR', 'coercion', 'The XOR function takes the parity of numeric values'],
      ['MAXIFS', 'array-or-reference', 'The MAXIFS function combines two criteria'],
      ['MINIFS', 'array-or-reference', 'The MINIFS function combines two criteria'],
      [
        'XMATCH',
        'array-or-reference',
        'The XMATCH function finds the next smaller key in an unordered column',
      ],
      [
        'XMATCH',
        'array-or-reference',
        'The XMATCH function finds the next larger key in an unordered column',
      ],
      ['XMATCH', 'array-or-reference', 'The XMATCH function searches a pattern from the end'],
      ['XMATCH', 'array-or-reference', 'The XMATCH function selects the last exact match'],
      [
        'XLOOKUP',
        'array-or-reference',
        'The XLOOKUP function reads the result of the next smaller key',
      ],
      [
        'XLOOKUP',
        'array-or-reference',
        'The XLOOKUP function reads the result of the next larger key',
      ],
      ['XLOOKUP', 'array-or-reference', 'The XLOOKUP function returns the last wildcard match'],
      ['XLOOKUP', 'array-or-reference', 'The XLOOKUP function returns the last exact match'],
      ['XLOOKUP', 'boundary', 'The XLOOKUP function returns the fallback after a miss'],
      ['XMATCH', 'error', 'The XMATCH function reports a missing position'],
      ['XLOOKUP', 'error', 'The XLOOKUP function reports a miss without a fallback'],
      ['IFNA', 'boundary', 'The IFNA function reads a blank fallback as zero'],
      ['IFNA', 'boundary', 'The IFNA function reads a blank input as zero'],
      ['IFS', 'boundary', 'The IFS function reads a blank result as zero'],
      ['IFS', 'error', 'The IFS function reports no matching condition'],
      ['SWITCH', 'error', 'The SWITCH function reports a miss with no default'],
      ['SWITCH', 'boundary', 'The SWITCH function reads a blank result as zero'],
      ['XOR', 'array-or-reference', 'The XOR function ignores text among logical values'],
      ['XOR', 'error', 'The XOR function requires a logical or numeric value'],
      ['MAXIFS', 'boundary', 'The MAXIFS function returns zero when no rows qualify'],
      ['MINIFS', 'boundary', 'The MINIFS function returns zero when no rows qualify'],
      ['MAXIFS', 'boundary', 'The MAXIFS function selects the only qualifying number'],
      ['MINIFS', 'boundary', 'The MINIFS function selects the first positive result'],
      ['XMATCH', 'array-or-reference', 'The XMATCH function finds a position in ascending order'],
      ['XMATCH', 'array-or-reference', 'The XMATCH function finds a position in descending order'],
      ['XMATCH', 'boundary', 'The XMATCH function finds a smaller key in descending order'],
      ['XMATCH', 'boundary', 'The XMATCH function finds a larger key in descending order'],
      ['XMATCH', 'error', 'The XMATCH function reports a miss below the first key'],
      ['XMATCH', 'array-or-reference', 'The XMATCH function matches digits in wildcard text'],
      ['XMATCH', 'array-or-reference', 'The XMATCH function treats a comparison sign as text'],
      [
        'XLOOKUP',
        'array-or-reference',
        'The XLOOKUP function skips the fallback slot in ascending order',
      ],
      [
        'XLOOKUP',
        'array-or-reference',
        'The XLOOKUP function finds the last column in descending order',
      ],
      [
        'XLOOKUP',
        'array-or-reference',
        'The XLOOKUP function selects a whole result row for a sum',
      ],
      ['XLOOKUP', 'boundary', 'The XLOOKUP function does not open the fallback on a binary hit'],
      ['XLOOKUP', 'boundary', 'The XLOOKUP function takes the fallback beyond the last key'],
      ['XLOOKUP', 'error', 'The XLOOKUP function treats an omitted fallback as missing'],
    ]
  ),
]);
