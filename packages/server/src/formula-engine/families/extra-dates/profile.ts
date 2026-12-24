/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The signatures and the profile of the extra dates family (server task 4.3).
//
// DAYS and ISOWEEKNUM are not predefined functions of ECMA-376 Part 1, 18.17.7:
// the function register lists them as extensions, and the standard gives no syntax, no
// argument order and no error for them. Each one is read here as another spelling of a
// calculation that a subclause does state:
// - DAYS(end-date, start-date): the days from start-date to end-date, the "D" count of DATEDIF
//   (18.17.7.75) with the dates in the other order. The signature states a negative count for a
//   start after the end, where DATEDIF gives #NUM!.
// - ISOWEEKNUM(serial-value): WEEKNUM(serial-value, 21), System 2 of 18.17.7.345, the week of
//   ISO 8601.
//
// Only the caller can select a signature. Workbook content cannot change
// the profile or supply a signature.
/** The functions of the family. */
export type ExtraFunction = 'DAYS' | 'ISOWEEKNUM';

/** The signature that a caller accepts for each function, as an exact text. */
export const SIGNATURES: Readonly<Record<ExtraFunction, string>> = Object.freeze({
  DAYS: 'DAYS(end-date, start-date) = days from start-date to end-date, negative when start-date is later',
  ISOWEEKNUM: 'ISOWEEKNUM(serial-value) = WEEKNUM(serial-value, 21)',
});

/**
 * The signatures that a trusted caller accepts: each function name with the exact text of
 * `SIGNATURES`. A name that is absent, or that has another text, does not calculate.
 */
export interface ExtraDatesProfile {
  readonly accepted: ReadonlyMap<string, string>;
}

/** Whether `profile` accepts the stated signature of `name`. */
export const accepts = (profile: ExtraDatesProfile | undefined, name: ExtraFunction): boolean =>
  profile?.accepted.get(name) === SIGNATURES[name];

/** A profile that accepts the stated signatures of `names`. For trusted configuration and tests. */
export function profileOf(names: readonly ExtraFunction[]): ExtraDatesProfile {
  return Object.freeze({ accepted: new Map(names.map((n) => [n, SIGNATURES[n]] as const)) });
}

/**
 * Why a call that the profile accepts is still not calculated. The family gives
 * `function-not-calculated` with the function name for each one.
 * - `day-rule`: a negative date with a fraction. Its day is its floor (18.17.4.2) or its
 *   truncation (18.17.7.75, 18.17.7.345), and the two differ there.
 * - `gap`: a day or a count of days that the 1900 date system of Part 4 does not state.
 * - `week-year`: an ISO 8601 week of another year, where 18.17.7.345 and its example disagree.
 */
export type ExtraGap = 'day-rule' | 'gap' | 'week-year';
