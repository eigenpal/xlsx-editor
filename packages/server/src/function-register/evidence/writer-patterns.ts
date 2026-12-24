/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual writer calculations with saved and reopened results.
// The tests cover these cases only. No signature is certified.
import type { EvidenceRecord } from '../types';
import { reviewed } from './reviewed';

export const WRITER_PATTERNS: readonly EvidenceRecord[] = Object.freeze([
  ...reviewed(
    'packages/server/src/workbook-calculation/__tests__/writer-patterns.test.ts',
    '768b6fca25146f3e938867fc182b72869ba10276ba545cfbdf42f5d3b4aed2f5',
    [
      [
        'REGEXTEST',
        'ordinary',
        'The REGEXTEST function requires the complete identifier between anchors',
      ],
      [
        'REGEXTEST',
        'ordinary',
        'The REGEXTEST function checks a second branch after the first fails',
      ],
      ['REGEXTEST', 'ordinary', 'The REGEXTEST function keeps the default case distinction'],
      [
        'REGEXTEST',
        'ordinary',
        'The REGEXTEST function uses word boundaries and an explicit case option',
      ],
      [
        'REGEXTEST',
        'boundary',
        'The REGEXTEST function can match an empty input between the anchors',
      ],
      [
        'REGEXTEST',
        'boundary',
        'The REGEXTEST function treats a supplementary character as one point',
      ],
      ['REGEXTEST', 'boundary', 'The REGEXTEST function keeps a final line feed outside the dot'],
      [
        'REGEXTEST',
        'coercion',
        'The REGEXTEST function converts a numeric cell before checking its sign',
      ],
      ['REGEXTEST', 'save', 'The REGEXTEST function keeps the stored prefix on a negated set'],
      ['REGEXTEST', 'error', 'The REGEXTEST function reports an unmatched bracket'],
      ['REGEXTEST', 'error', 'The REGEXTEST function passes an input error through'],
      ['REGEXTEST', 'error', 'The REGEXTEST function reports a backwards character range'],
      ['REGEXEXTRACT', 'ordinary', 'The REGEXEXTRACT function extracts a run of digits as text'],
      [
        'REGEXEXTRACT',
        'ordinary',
        'The REGEXEXTRACT function prefers the first successful alternative',
      ],
      [
        'REGEXEXTRACT',
        'ordinary',
        'The REGEXEXTRACT function keeps the first start even when another start finishes earlier',
      ],
      [
        'REGEXEXTRACT',
        'ordinary',
        'The REGEXEXTRACT function defers the shortest repetition until the suffix matches',
      ],
      [
        'REGEXEXTRACT',
        'ordinary',
        'The REGEXEXTRACT function backs off the greedy prefix for its final token',
      ],
      [
        'REGEXEXTRACT',
        'ordinary',
        'The REGEXEXTRACT function counts a noncapturing group as one repeated term',
      ],
      [
        'REGEXEXTRACT',
        'boundary',
        'The REGEXEXTRACT function keeps an escaped literal and a backslash',
      ],
      [
        'REGEXEXTRACT',
        'array-or-reference',
        'The REGEXEXTRACT function returns each nonoverlapping match in order',
      ],
      [
        'REGEXEXTRACT',
        'array-or-reference',
        'The REGEXEXTRACT function gives one column per match',
      ],
      [
        'REGEXEXTRACT',
        'array-or-reference',
        'The REGEXEXTRACT function gives one column per capture in the first match',
      ],
      [
        'REGEXEXTRACT',
        'array-or-reference',
        'The REGEXEXTRACT function keeps the order of nested capture groups',
      ],
      ['REGEXEXTRACT', 'save', 'The REGEXEXTRACT function reads a text cell with a stored prefix'],
      [
        'REGEXEXTRACT',
        'error',
        'The REGEXEXTRACT function returns the missing value error for no match',
      ],
      ['REGEXEXTRACT', 'error', 'The REGEXEXTRACT function reports an invalid extraction mode'],
      ['REGEXREPLACE', 'ordinary', 'The REGEXREPLACE function changes all nonoverlapping matches'],
      [
        'REGEXREPLACE',
        'ordinary',
        'The REGEXREPLACE function changes the requested match from the end',
      ],
      ['REGEXREPLACE', 'ordinary', 'The REGEXREPLACE function changes only the second match'],
      [
        'REGEXREPLACE',
        'ordinary',
        'The REGEXREPLACE function uses all matches when the occurrence argument is empty',
      ],
      [
        'REGEXREPLACE',
        'ordinary',
        'The REGEXREPLACE function reorders captured groups on every match',
      ],
      [
        'REGEXREPLACE',
        'boundary',
        'The REGEXREPLACE function leaves the input unchanged beyond the match count',
      ],
      [
        'REGEXREPLACE',
        'boundary',
        'The REGEXREPLACE function advances after matching a boundary without consuming text',
      ],
      ['REGEXREPLACE', 'save', 'The REGEXREPLACE function uses groups inside the stored extension'],
      ['REGEXREPLACE', 'error', 'The REGEXREPLACE function passes an arithmetic error through'],
      ['REGEXREPLACE', 'error', 'The REGEXREPLACE function rejects a reversed repetition interval'],
    ]
  ),
]);
