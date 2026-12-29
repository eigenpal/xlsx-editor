/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The closed reason list of design D7 (workbook-formulas task 1.1).
import { describe, expect, test } from 'bun:test';
import {
  DOUBLE_ARITHMETIC,
  MAX_SUBJECT_LENGTH,
  OUTSIDE_SUBSET_SUBJECTS,
  REASON_SUBJECTS,
  UNSUPPORTED_REASONS,
  isOutsideSubsetSubject,
  isUnsupportedReason,
  subjectText,
} from '../reasons';

describe('the unsupported reasons', () => {
  test('the list is the table of design D7, in its order', () => {
    expect([...UNSUPPORTED_REASONS]).toEqual([
      'function-not-calculated',
      'outside-subset',
      'input-not-calculated',
      'circular-reference',
      'text-conversion',
      'text-locale',
      'unsorted-lookup',
      'unknown-input',
      'no-clock',
      'unreadable-formula',
      'work-limit',
    ]);
  });

  test('the outside-subset subjects are the kinds of design D7', () => {
    expect([...OUTSIDE_SUBSET_SUBJECTS]).toEqual([
      'array-formula',
      'data-table',
      'dynamic-range',
      'array-operation',
      'structured-reference',
      'external-reference',
      'sheet-range',
      'complex-name',
      'duplicate-name',
      'unavailable-sheet',
      'unreached-sheet',
    ]);
  });

  test('each reason has exactly one subject kind', () => {
    expect([...REASON_SUBJECTS.keys()]).toEqual([...UNSUPPORTED_REASONS]);
    expect(UNSUPPORTED_REASONS.filter((r) => REASON_SUBJECTS.get(r) !== 'none').sort()).toEqual([
      'function-not-calculated',
      'input-not-calculated',
      'outside-subset',
      'unknown-input',
      'work-limit',
    ]);
  });

  test('the guards accept the list only', () => {
    for (const reason of UNSUPPORTED_REASONS) expect(isUnsupportedReason(reason)).toBe(true);
    for (const value of [DOUBLE_ARITHMETIC, '#VALUE!', 'unsupported', '', '__proto__', 'toString'])
      expect(isUnsupportedReason(value)).toBe(false);
    for (const kind of OUTSIDE_SUBSET_SUBJECTS) expect(isOutsideSubsetSubject(kind)).toBe(true);
    for (const value of ['outside-subset', 'constructor', 'ARRAY-FORMULA'])
      expect(isOutsideSubsetSubject(value)).toBe(false);
  });

  test('double-arithmetic is an approximation, not a reason', () => {
    expect(DOUBLE_ARITHMETIC).toBe('double-arithmetic');
    expect(isUnsupportedReason(DOUBLE_ARITHMETIC)).toBe(false);
  });
});

describe('subjectText', () => {
  test('keeps a subject of at most 64 code units', () => {
    expect(MAX_SUBJECT_LENGTH).toBe(64);
    const subject = 'F'.repeat(64);
    expect(subjectText(subject)).toBe(subject);
    expect(subjectText('SUM')).toBe('SUM');
  });

  test('cuts a longer subject to 64 code units', () => {
    expect(subjectText('N'.repeat(65))).toBe('N'.repeat(64));
    expect(subjectText('N'.repeat(8192))).toHaveLength(64);
  });

  test('never ends with the high half of a surrogate pair', () => {
    const subject = `${'a'.repeat(63)}\u{1F600}tail`;
    expect(subjectText(subject)).toBe('a'.repeat(63));
    const whole = `${'a'.repeat(62)}\u{1F600}tail`;
    expect(subjectText(whole)).toBe(`${'a'.repeat(62)}\u{1F600}`);
  });
});
