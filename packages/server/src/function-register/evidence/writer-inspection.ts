/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual writer calculations with saved and reopened results.
// The tests cover these cases only. No signature is certified.
import type { EvidenceRecord } from '../types';
import { reviewed } from './reviewed';

export const WRITER_INSPECTION: readonly EvidenceRecord[] = Object.freeze([
  ...reviewed(
    'packages/server/src/workbook-calculation/__tests__/writer-inspection.test.ts',
    'da9ce4c421b14fa56edde57f23250c66a5c2ffe846a5c908cc402c6765f045c7',
    [
      [
        'ISFORMULA',
        'ordinary',
        'The ISFORMULA function detects its own formula without a value cycle',
      ],
      ['ISFORMULA', 'ordinary', 'The ISFORMULA function rejects a missing cell as a formula'],
      ['ISFORMULA', 'ordinary', 'The ISFORMULA function identifies formulas that return errors'],
      ['ISFORMULA', 'error', 'The ISFORMULA function requires a reference'],
      ['FORMULATEXT', 'ordinary', 'The FORMULATEXT function reads the edit text of its own cell'],
      ['FORMULATEXT', 'ordinary', 'The FORMULATEXT function uses the upper left of a range'],
      [
        'FORMULATEXT',
        'ordinary',
        'The FORMULATEXT function keeps quoted names and shows the editable spelling',
      ],
      [
        'FORMULATEXT',
        'error',
        'The FORMULATEXT function returns the missing value error for an empty cell',
      ],
      ['FORMULATEXT', 'error', 'The FORMULATEXT function refuses a number as a cell address'],
      ['SHEET', 'ordinary', 'The SHEET function counts from one using the formula location'],
      ['SHEET', 'ordinary', 'The SHEET function accepts a sheet name with different case'],
      ['SHEET', 'ordinary', 'The SHEET function identifies a sheet from a column reference'],
      ['SHEET', 'ordinary', 'The SHEET function finds a very hidden sheet by name'],
      ['SHEET', 'error', 'The SHEET function reports an absent name'],
      ['SHEETS', 'ordinary', 'The SHEETS function includes hidden sheets in the workbook count'],
      ['SHEETS', 'ordinary', 'The SHEETS function counts a single sheet for a block'],
      ['SHEETS', 'error', 'The SHEETS function requires a reference when an argument is present'],
    ]
  ),
]);
