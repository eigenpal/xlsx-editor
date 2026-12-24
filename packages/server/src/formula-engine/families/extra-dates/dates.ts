/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// DAYS and ISOWEEKNUM of the extra dates family, with the signatures of `profile.ts`, over the
// date systems of ECMA-376 Part 1, 18.17.4.1, and Part 4, 15.3.4 (`calendar/serial.ts`).
//
// - Each argument is one value, read as the calendar family reads a date argument
//   (`serialArg`): a serial date-time, or a date text of 18.17.4. An unsupported argument stops
//   the call first, then the leftmost error (`argumentStop`).
// - A day is the floor of its serial date-time (18.17.4.2) or its truncation (18.17.7.75 and
//   18.17.7.345). The two agree on every date that is not negative or that is whole. A negative
//   date with a fraction is open (`day-rule`): no text states which rule these spellings take.
// - A date out of the range of the calendar is #NUM!, as in DATEDIF and WEEKNUM.
// - DAYS is the end day minus the start day. A count of days that reaches the days that the 1900
//   date system of Part 4 does not state is open (`gap`), as DATEDIF "D" is refused there.
// - ISOWEEKNUM is the ISO 8601 week of WEEKNUM System 2 (`weekOfOwnYear`). Any day of 1900 in the 1900
//   date system of Part 4 is open (`gap`), as WEEKNUM refuses it: that holds every day there
//   with no stated date or no stated weekday (`calendar/serial.ts`).
// - A day whose ISO 8601 week belongs to the year before or after its own (early January in week
//   52 or 53, late December in week 1) is open (`week-year`), and WEEKNUM refuses it. There the text of 18.17.7.345
//   ("The week containing the first Thursday of the year is the first week ... [ISO 8601]")
//   and its example (`WEEKNUM(DATE(2006,1,1),21) results in 1`, a Sunday before the first
//   Monday of 2006, which ISO 8601 puts in week 52 of 2005) disagree.
// - Each call does a fixed amount of work: no loop depends on an argument.
import { numberResult, type Stop } from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import type { FunctionArg, FunctionContext, FunctionEntry } from '../../functions';
import { ONE } from '../../functions/table';
import { serialArg } from '../calendar/args';
import { civilDate, countReachesGap, dayOfSerial, hasGap } from '../calendar/serial';
import { NUM, argumentStop, calendarEntry, type CalendarEnv } from '../calendar/shared';
import { weekOfOwnYear } from '../calendar/weeks';
import type { ExtraGap } from './profile';

/** A call that the family does not calculate, with its gap. */
export interface Open {
  readonly kind: 'open';
  readonly gap: ExtraGap;
}

export const open = (gap: ExtraGap): Open => ({ kind: 'open', gap });

export type Outcome = StackValue | Open;

/** The civil day of a date argument, or the value that stops the call. */
function dayOf(
  arg: FunctionArg | undefined,
  env: CalendarEnv,
  context: FunctionContext,
  name: string
): number | Stop | Open {
  const v = serialArg(arg, env, context, name);
  if (typeof v !== 'number') return v;
  if (v < 0 && !Number.isInteger(v)) return open('day-rule');
  const day = dayOfSerial(env.calendar, Math.trunc(v));
  if (day === 'range') return NUM;
  return day === 'gap' ? open('gap') : day;
}

/** DAYS(end-date, start-date). */
export function days(
  args: readonly FunctionArg[],
  context: FunctionContext,
  env: CalendarEnv
): Outcome {
  const stop = argumentStop(args);
  if (stop) return stop;
  const end = dayOf(args[0], env, context, 'DAYS');
  if (typeof end !== 'number') return end;
  const start = dayOf(args[1], env, context, 'DAYS');
  if (typeof start !== 'number') return start;
  if (countReachesGap(env.calendar, Math.min(start, end))) return open('gap');
  return numberResult(end - start);
}

/** ISOWEEKNUM(serial-value). */
export function isoweeknum(
  args: readonly FunctionArg[],
  context: FunctionContext,
  env: CalendarEnv
): Outcome {
  const stop = argumentStop(args);
  if (stop) return stop;
  const day = dayOf(args[0], env, context, 'ISOWEEKNUM');
  if (typeof day !== 'number') return day;
  if (hasGap(env.calendar) && civilDate(day).year === 1900) return open('gap');
  const week = weekOfOwnYear(day);
  return week === undefined ? open('week-year') : numberResult(week);
}

/** The entry of a date function, which calculates only with a calendar and an accepted profile. */
export function dateEntry(
  name: string,
  min: number,
  env: CalendarEnv | undefined,
  compute: (args: readonly FunctionArg[], context: FunctionContext, env: CalendarEnv) => Outcome,
  settle: (name: string, outcome: Outcome) => StackValue
): FunctionEntry {
  return calendarEntry(name, { min, max: min, kind: ONE }, env, (args, context, e) =>
    settle(name, compute(args, context, e))
  );
}
