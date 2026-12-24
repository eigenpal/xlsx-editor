/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The scalar text family of server-workbook-calculation task 4.3: the function entries that a
// connected calculation gives to `evaluateTree` (`EvalContext.functions`). The text group of the
// engine keeps CONCATENATE, LEFT, LEN, LOWER, MID, RIGHT, TRIM and UPPER; this family adds the
// other text functions of ECMA-376 Part 1, 18.17.7, that the standard or a committed record
// settles. A name or a mode without that evidence is not in the map, or gives
// `function-not-calculated` for the call, so the engine does not calculate it.
//
// The caller gives the locale and the date system as options: the engine never takes them from
// the host. A call whose result depends on an option that the caller does not give is
// `text-locale` (a locale) or `function-not-calculated` (a date system).
import type { FunctionEntry } from '../../functions/table';
import { CHARACTER_ENTRIES } from './characters';
import { textEntry, type DateSystem } from './format';
import { checkLocale, numberEntries, type NegativeMoney, type TextLocale } from './numbers';
import { STRING_ENTRIES } from './strings';

export type { DateSystem, NegativeMoney, TextLocale };

/** What the caller knows about the workbook and the user. */
export interface TextFamilyOptions {
  /** The number symbols of the locale that DOLLAR, VALUE and TEXT write and read. */
  readonly locale?: TextLocale;
  /** The date system of the workbook (18.17.4.1) that TEXT writes dates in. */
  readonly dateSystem?: DateSystem;
}

/**
 * The entries of the scalar text family, by folded name. A locale that is not complete, or whose
 * symbols are not bounded, throws a `TypeError`.
 */
export function entries(options: TextFamilyOptions = {}): ReadonlyMap<string, FunctionEntry> {
  const locale = options.locale === undefined ? undefined : checkLocale(options.locale);
  const system = options.dateSystem;
  if (system !== undefined && system !== '1900' && system !== '1904')
    throw new TypeError('text family: dateSystem must be "1900" or "1904"');
  return new Map<string, FunctionEntry>([
    ...CHARACTER_ENTRIES,
    ...STRING_ENTRIES,
    ...numberEntries(locale),
    ['TEXT', textEntry(locale, system)],
  ]);
}
