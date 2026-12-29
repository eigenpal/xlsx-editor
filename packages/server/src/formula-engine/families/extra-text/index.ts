/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The extra text family of connected calculation (server-workbook-calculation tasks 4.3 and
// 4.5): CONCAT, TEXTJOIN, TEXTBEFORE, TEXTAFTER, TEXTSPLIT, UNICHAR, UNICODE, VALUETOTEXT,
// ARRAYTOTEXT and NUMBERVALUE. ECMA-376 Part 1 defines none of these names: the register lists
// each one as an extension. So the family needs an explicit profile: no entry is in the first set
// or the function table, and a caller that does not pass `entries` gets
// `function-not-calculated` for each name.
//
// The entries use the function table interfaces of `functions/table.ts`. A caller passes the map
// as the connected functions of a run, which take precedence over the first set (`callEntry`).
// The parser folds the `_xlfn.` prefix of a stored name. The family places no spill and enables
// no array formula: TEXTSPLIT gives its array only to an argument that takes several values.
//
// The separators that depend on a locale come from the caller: `locale` for NUMBERVALUE (the
// `TextLocale` of the scalar text family) and `arrayText` for ARRAYTOTEXT. With no such option,
// a call that needs them gives `text-locale`.
import type { FunctionEntry } from '../../functions/table';
import { checkLocale, type TextLocale } from '../text/numbers';
import { UNICHAR, UNICODE } from './codes';
import { CONCAT, TEXTJOIN } from './join';
import { numberValueEntry } from './number-value';
import { arrayToTextEntry, VALUETOTEXT, type ArrayTextProfile } from './show';
import { TEXTAFTER, TEXTBEFORE, TEXTSPLIT } from './split';

export type { ArrayTextProfile, TextLocale };

/** What the extra text family reads besides its arguments. */
export interface ExtraTextOptions {
  /** The number symbols of NUMBERVALUE when a call gives no separator. */
  readonly locale?: TextLocale;
  /** The separators of ARRAYTOTEXT. */
  readonly arrayText?: ArrayTextProfile;
}

/** The entries of the extra text family, by folded name. Throws a `TypeError` for a bad option. */
export function entries(options: ExtraTextOptions = {}): ReadonlyMap<string, FunctionEntry> {
  const locale = options.locale === undefined ? undefined : checkLocale(options.locale);
  return new Map<string, FunctionEntry>([
    ['CONCAT', CONCAT],
    ['TEXTJOIN', TEXTJOIN],
    ['TEXTBEFORE', TEXTBEFORE],
    ['TEXTAFTER', TEXTAFTER],
    ['TEXTSPLIT', TEXTSPLIT],
    ['UNICHAR', UNICHAR],
    ['UNICODE', UNICODE],
    ['VALUETOTEXT', VALUETOTEXT],
    ['ARRAYTOTEXT', arrayToTextEntry(options.arrayText)],
    ['NUMBERVALUE', numberValueEntry(locale)],
  ]);
}
