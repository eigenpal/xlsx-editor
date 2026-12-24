/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual writer calculations with saved and reopened results.
// The tests cover these cases only. No signature is certified.
import type { EvidenceRecord } from '../types';
import { reviewed } from './reviewed';

export const WRITER_FIELDS: readonly EvidenceRecord[] = Object.freeze([
  ...reviewed(
    'packages/server/src/workbook-calculation/__tests__/writer-fields.test.ts',
    'a4974026b1e23ecadb49fd46e3f16eaa52dbc329aa8939221a0c899a90a53f37',
    [
      ['ENTITY', 'ordinary', 'The ENTITY function builds a record for a local expression'],
      [
        'FIELDVALUE',
        'ordinary',
        'The FIELDVALUE function reads a local field without an external source',
      ],
      [
        'FORMATNUMBER',
        'ordinary',
        'The FORMATNUMBER function returns an unchanged number when no code is supplied',
      ],
      ['FORMATNUMBER', 'ordinary', 'The FORMATNUMBER function uses the number in arithmetic'],
      ['FORMATNUMBER', 'save', 'The FORMATNUMBER function removes a preferred number format'],
      [
        'FORMATNUMBER',
        'boundary',
        'The FORMATNUMBER function keeps the amount even with an empty display code',
      ],
      ['FORMATNUMBER', 'coercion', 'The FORMATNUMBER function leaves logical values unchanged'],
      ['FORMATNUMBER', 'coercion', 'The FORMATNUMBER function leaves a text value unchanged'],
      [
        'FORMATNUMBER',
        'array-or-reference',
        'The FORMATNUMBER function formats each numeric item in a range before summation',
      ],
      [
        'FORMATNUMBER',
        'ordinary',
        'The FORMATNUMBER function lets a comparison read the original value',
      ],
      ['FORMATNUMBER', 'ordinary', 'The FORMATNUMBER function leaves a constructed entity intact'],
      ['FORMATNUMBER', 'error', 'The FORMATNUMBER function propagates the input error'],
      [
        '.GetFieldNames',
        'ordinary',
        'The .GetFieldNames function orders names independently of insertion order',
      ],
      [
        '.GetFieldNames',
        'save',
        'The .GetFieldNames function keeps the last spelling of a repeated name',
      ],
      [
        '.GetFieldNames',
        'array-or-reference',
        'The .GetFieldNames function gives one name per row',
      ],
      [
        '.GetFieldNames',
        'ordinary',
        'The .GetFieldNames function counts distinct names after replacement',
      ],
      [
        '.GetFieldNames',
        'boundary',
        'The .GetFieldNames function keeps an ordinary key with two leading underscores',
      ],
      [
        '.GetFieldNames',
        'error',
        'The .GetFieldNames function propagates an error in the receiver',
      ],
      [
        '.GetFieldValues',
        'array-or-reference',
        'The .GetFieldValues function selects the name from a worksheet',
      ],
      ['.GetFieldValues', 'ordinary', 'The .GetFieldValues function sums the selected fields'],
      [
        '.GetFieldValues',
        'ordinary',
        'The .GetFieldValues function returns values in the requested order',
      ],
      [
        '.GetFieldValues',
        'ordinary',
        'The .GetFieldValues function keeps values aligned with sorted names',
      ],
      [
        '.GetFieldValues',
        'array-or-reference',
        'The .GetFieldValues function can read an input range as fields',
      ],
      [
        '.GetFieldValues',
        'coercion',
        'The .GetFieldValues function matches a numeric name to its text',
      ],
      [
        '.GetFieldValues',
        'ordinary',
        'The .GetFieldValues function can select a literal dotted name',
      ],
      ['.GetFieldValues', 'error', 'The .GetFieldValues function reports a missing name'],
      [
        '.GetFieldValues',
        'error',
        'The .GetFieldValues function lets error handling detect a missing name',
      ],
      [
        '.GetFields',
        'array-or-reference',
        'The .GetFields function puts names and values in two columns',
      ],
      [
        '.GetFields',
        'ordinary',
        'The .GetFields function keeps the case of a requested name in the first column',
      ],
      ['.GetFields', 'ordinary', 'The .GetFields function uses the order of the request'],
      [
        '.GetFields',
        'ordinary',
        'The .GetFields function keeps each name next to its value in the sorted array',
      ],
      ['.GetFields', 'ordinary', 'The .GetFields function returns a logical field in column two'],
      [
        '.GetFields',
        'error',
        'The .GetFields function returns the error in the missing value slot',
      ],
      [
        '.HasField',
        'ordinary',
        'The .HasField function matches names without regard to letter case',
      ],
      ['.HasField', 'ordinary', 'The .HasField function returns false for an absent name'],
      ['.HasField', 'ordinary', 'The .HasField function matches a field with a false value'],
      [
        '.HasField',
        'array-or-reference',
        'The .HasField function tests an array of names without losing its shape',
      ],
      ['.HasField', 'boundary', 'The .HasField function does not inherit a prototype member'],
      [
        '.HasField',
        'ordinary',
        'The .HasField function drops the attached fields after arithmetic',
      ],
      ['.HasField', 'ordinary', 'The .HasField function reads a field on a local value'],
      ['.HasField', 'error', 'The .HasField function propagates an error in a field name'],
      [
        '.RemoveFields',
        'ordinary',
        'The .RemoveFields function removes a named field and leaves others intact',
      ],
      ['.RemoveFields', 'ordinary', 'The .RemoveFields function ignores an absent name'],
      [
        '.RemoveFields',
        'save',
        'The .RemoveFields function returns the original scalar after the last field is removed',
      ],
      [
        '.RemoveFields',
        'array-or-reference',
        'The .RemoveFields function removes multiple names supplied in an array',
      ],
      [
        '.RemoveFields',
        'ordinary',
        'The .RemoveFields function keeps the original value immutable',
      ],
      [
        '.RemoveFields',
        'ordinary',
        'The .RemoveFields function retains an entity label when no fields remain',
      ],
      [
        '.RemoveFields',
        'error',
        'The .RemoveFields function reports an attempt to read the removed field',
      ],
      [
        '.SetEntityText',
        'ordinary',
        'The .SetEntityText function updates the label of a local entity',
      ],
      [
        '.SetEntityText',
        'ordinary',
        'The .SetEntityText function leaves an existing field unchanged',
      ],
      ['.SetEntityText', 'boundary', 'The .SetEntityText function allows a blank label'],
      [
        '.SetEntityText',
        'array-or-reference',
        'The .SetEntityText function takes a label from another sheet',
      ],
      ['.SetEntityText', 'error', 'The .SetEntityText function rejects a number with fields'],
      ['.SetEntityText', 'error', 'The .SetEntityText function rejects plain text'],
      ['.SetFields', 'ordinary', 'The .SetFields function reads back a new field'],
      ['.SetFields', 'ordinary', 'The .SetFields function keeps a number usable in arithmetic'],
      [
        '.SetFields',
        'ordinary',
        'The .SetFields function keeps a logical base usable in a condition',
      ],
      ['.SetFields', 'ordinary', 'The .SetFields function keeps text usable in concatenation'],
      ['.SetFields', 'ordinary', 'The .SetFields function updates the value of a field'],
      [
        '.SetFields',
        'array-or-reference',
        'The .SetFields function copies the aligned keys and values of another entity',
      ],
      [
        '.SetFields',
        'array-or-reference',
        'The .SetFields function uses a cell as the receiver and preserves its value',
      ],
      ['.SetFields', 'boundary', 'The .SetFields function treats the full key as text'],
      ['.SetFields', 'error', 'The .SetFields function propagates an error in the name'],
      ['.SetIcon', 'ordinary', 'The .SetIcon function keeps the numeric base'],
      ['.SetIcon', 'save', 'The .SetIcon function allows removal of an assigned icon'],
      ['.SetIcon', 'ordinary', 'The .SetIcon function keeps attached fields'],
      [
        '.SetIcon',
        'coercion',
        'The .SetIcon function uses an integer index for a fractional number',
      ],
      [
        '.SetIcon',
        'boundary',
        'The .SetIcon function preserves the value when the index exceeds the built in set',
      ],
      ['.SetIcon', 'ordinary', 'The .SetIcon function keeps the label of a constructed entity'],
      ['.SetIcon', 'error', 'The .SetIcon function rejects an icon name'],
      [
        '.SetNumberFormat',
        'ordinary',
        'The .SetNumberFormat function keeps a numeric value for subtraction',
      ],
      ['.SetNumberFormat', 'save', 'The .SetNumberFormat function removes a preferred format'],
      ['.SetNumberFormat', 'ordinary', 'The .SetNumberFormat function keeps the field map intact'],
      [
        '.SetNumberFormat',
        'coercion',
        'The .SetNumberFormat function leaves logical values unchanged',
      ],
      [
        '.SetNumberFormat',
        'array-or-reference',
        'The .SetNumberFormat function can format numeric cells for an aggregate',
      ],
      [
        '.SetNumberFormat',
        'boundary',
        'The .SetNumberFormat function preserves an empty format through another field operation',
      ],
      ['.SetNumberFormat', 'error', 'The .SetNumberFormat function propagates a format error'],
    ]
  ),
]);
