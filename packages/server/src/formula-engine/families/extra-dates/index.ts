/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// DAYS and ISOWEEKNUM use the explicit signatures in profile.ts.
//
// - Without a profile that accepts the exact signature text of a function, its entry refuses each
//   call with `function-not-calculated` and its name, before it evaluates an argument.
// - DAYS and ISOWEEKNUM also need the calendar of the workbook (`options.calendar`), as the calendar
//   family does; without one they refuse the same way.
// - A function name with the prefix `_xlfn.`, the saved spelling of an extension, names the same
//   entry (design D2 of `workbook-formulas`): the parser removes the prefix.
// - Each parameter takes one value. An array or a range gives one value as for any one-value
//   parameter (design D4), and no result is an array, so nothing spills.
// - A call that the profile accepts but that is open (`ExtraGap`) also gives
//   `function-not-calculated` with its name; `options.onOpen` receives the gap first.
import { unsupported } from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import type { FunctionArg, FunctionContext, FunctionEntry } from '../../functions';
import type { Calendar } from '../calendar/serial';
import type { CalendarEnv } from '../calendar/shared';
import { dateEntry, days, isoweeknum, type Outcome } from './dates';
import { accepts, type ExtraDatesProfile, type ExtraFunction, type ExtraGap } from './profile';

export {
  profileOf,
  SIGNATURES,
  type ExtraDatesProfile,
  type ExtraFunction,
  type ExtraGap,
} from './profile';

/** The options of the family. */
export interface ExtraDatesOptions {
  /** The signatures that the caller accepts. With none, no entry calculates. */
  readonly profile?: ExtraDatesProfile;
  /** The date system and the conformance class of the workbook, for DAYS and ISOWEEKNUM. */
  readonly calendar?: Calendar;
  /** Called with the gap of each open call, before the call refuses. For diagnostics only. */
  readonly onOpen?: (name: ExtraFunction, gap: ExtraGap) => void;
}

const notCalculated = (name: string) => unsupported('function-not-calculated', name);

/** The entries of the family, by folded name. */
export function entries(options: ExtraDatesOptions = {}): ReadonlyMap<string, FunctionEntry> {
  const { profile, onOpen } = options;
  const settle = (name: string, outcome: Outcome): StackValue => {
    if (outcome.kind !== 'open') return outcome;
    onOpen?.(name as ExtraFunction, outcome.gap);
    return notCalculated(name);
  };
  const env: CalendarEnv | undefined = options.calendar
    ? { calendar: options.calendar }
    : undefined;
  const date = (
    name: ExtraFunction,
    count: number,
    compute: (args: readonly FunctionArg[], context: FunctionContext, env: CalendarEnv) => Outcome
  ) => dateEntry(name, count, accepts(profile, name) ? env : undefined, compute, settle);
  return new Map<string, FunctionEntry>([
    ['DAYS', date('DAYS', 2, days)],
    ['ISOWEEKNUM', date('ISOWEEKNUM', 1, isoweeknum)],
  ]);
}
