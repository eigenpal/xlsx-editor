/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The closed list of unsupported results of the isolated formula engine (design D7 of the change
// `workbook-formulas`). For each formula cell the engine returns a calculated value or one of
// these reasons, never a guessed value. A run never adds a reason outside this list.
//
// The subject of a reason names what the engine could not calculate. A subject that comes from
// the file, such as a function name or a sheet name, is cut to `MAX_SUBJECT_LENGTH` code units.
// The error values that the engine does calculate are those of ECMA-376 Part 1, 18.17.3, and are
// values, not reasons.

/** Each unsupported reason, in the order of the table of design D7. Append only: a copy lists it by position. */
export const UNSUPPORTED_REASONS = [
  /** A function outside the first set, other than `INDIRECT` and `OFFSET`. Subject: its name. */
  'function-not-calculated',
  /** A kind of "Later changes", or input that the source cannot give. Subject: one of `OUTSIDE_SUBSET_SUBJECTS`. */
  'outside-subset',
  /** A read of a reached cell that is unsupported, or a `blocked` cell. Subject: the input cell. */
  'input-not-calculated',
  /** A reached cell in a cycle. No subject. */
  'circular-reference',
  /** A conversion between text and a number or a logical value that depends on the locale. No subject. */
  'text-conversion',
  /** A text comparison or a case change outside ASCII. No subject. */
  'text-locale',
  /** An approximate lookup over keys that are not strictly sorted and of one type. No subject. */
  'unsorted-lookup',
  /** An `unknown` input, or a formula cell outside the run with no stored `x:v`. Subject: the cell. */
  'unknown-input',
  /** `TODAY` or `NOW` in a run with no `now`. No subject. */
  'no-clock',
  /** Text that the tokenizer or the parser cannot read. No subject. */
  'unreadable-formula',
  /** A call that needs more work than the run can give it. Subject: the function name. */
  'work-limit',
] as const;

/** One unsupported reason of design D7. */
export type UnsupportedReason = (typeof UNSUPPORTED_REASONS)[number];

/** The subjects of `outside-subset`: each kind of "Later changes", and the sheets a source cannot give. */
export const OUTSIDE_SUBSET_SUBJECTS = [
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
] as const;

/** One subject of `outside-subset`. */
export type OutsideSubsetSubject = (typeof OUTSIDE_SUBSET_SUBJECTS)[number];

/**
 * What the subject of each reason names: a function name, an `outside-subset` kind, an A1 cell
 * reference (with the sheet name when the cell is on another sheet), or nothing.
 */
export const REASON_SUBJECTS: ReadonlyMap<
  UnsupportedReason,
  'function' | 'kind' | 'cell' | 'none'
> = new Map([
  ['function-not-calculated', 'function'],
  ['outside-subset', 'kind'],
  ['input-not-calculated', 'cell'],
  ['circular-reference', 'none'],
  ['text-conversion', 'none'],
  ['text-locale', 'none'],
  ['unsorted-lookup', 'none'],
  ['unknown-input', 'cell'],
  ['no-clock', 'none'],
  ['unreadable-formula', 'none'],
  ['work-limit', 'function'],
]);

/**
 * The named approximation of a calculated number. The engine computes in the doubles of
 * ECMA-376 Part 1, 18.17.5.2, and reads a literal as the nearest double. A stored `x:v` can hold a
 * result that is rounded near 15 significant digits, and 18.17.5.4 picks the smaller magnitude
 * for a literal halfway between two doubles, where the engine picks the even one. Such a
 * difference is this approximation, never an unsupported result. The calculation case file names
 * each case that expects it (design D3 and D7).
 */
export const DOUBLE_ARITHMETIC = 'double-arithmetic' as const;

/** The longest subject from the file, in UTF-16 code units. */
export const MAX_SUBJECT_LENGTH = 64;

const REASONS: ReadonlySet<string> = new Set(UNSUPPORTED_REASONS);
const KINDS: ReadonlySet<string> = new Set(OUTSIDE_SUBSET_SUBJECTS);

/** Whether `value` is one reason of the closed list. */
export const isUnsupportedReason = (value: string): value is UnsupportedReason =>
  REASONS.has(value);

/** Whether `value` is one subject of `outside-subset`. */
export const isOutsideSubsetSubject = (value: string): value is OutsideSubsetSubject =>
  KINDS.has(value);

/**
 * A subject from the file, cut to `MAX_SUBJECT_LENGTH` code units. The cut never leaves the high
 * half of a surrogate pair at the end, so the subject stays well-formed text.
 */
export function subjectText(text: string): string {
  if (text.length <= MAX_SUBJECT_LENGTH) return text;
  const last = text.charCodeAt(MAX_SUBJECT_LENGTH - 1);
  const end = last >= 0xd800 && last <= 0xdbff ? MAX_SUBJECT_LENGTH - 1 : MAX_SUBJECT_LENGTH;
  return text.slice(0, end);
}
