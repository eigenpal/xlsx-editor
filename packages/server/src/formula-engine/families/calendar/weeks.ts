/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Weeks of the calendar family (server task 4.3): WEEKDAY (ECMA-376 Part 1, 18.17.7.344) and
// WEEKNUM (18.17.7.345).
//
// - The serial value is truncated toward zero, as both subclauses state, and the flag too. A day
//   out of the range of the calendar, or a flag outside the table of the subclause, is `#NUM!`.
//   A day with no stated weekday (`serial.ts`) is refused, and so is a WEEKNUM of a day of 1900
//   in the 1900 date system of Part 4.
// - WEEKDAY numbers the weekday from the first day of the convention that the flag names.
// - WEEKNUM System 1 numbers the week that holds January 1 as week 1, with weeks that begin on
//   the day that the flag names. System 2 (flag 21) is the week of ISO 8601: the week that
//   holds the first Thursday of the year is week 1, and weeks begin on Monday. A day whose week
//   belongs to the year before or after its own is refused (`weekOfOwnYear`), and ISOWEEKNUM
//   refuses it too.
// - A written empty flag is not calculated. As an empty value (`fixtures/calculated.json`,
//   `VlookupEmptyFlag`) it is 0, a flag outside the table, and as an omitted flag it is 1. No
//   text or committed record selects one for these two functions.
import { numberResult } from '../../../formula/formula-values';
import type { FunctionEntry } from '../../functions';
import { ONE } from '../../functions/table';
import { dayArg, intArg } from './args';
import { civilDate, civilDay, hasGap, weekdayOf } from './serial';
import { NUM, argumentStop, calendarEntry, notCalculated, type CalendarEnv } from './shared';

/**
 * The first weekday (0 Sunday to 6 Saturday) of each WEEKDAY flag that numbers from 1, and of
 * each WEEKNUM flag of System 1: the two tables of the subclauses name the same days.
 */
const WEEKDAY_START: ReadonlyMap<number, number> = new Map([
  [1, 0],
  [2, 1],
  [11, 1],
  [12, 2],
  [13, 3],
  [14, 4],
  [15, 5],
  [16, 6],
  [17, 0],
]);

/** The ISO 8601 week of a civil day: weeks from Monday, week 1 holds the first Thursday. */
export function isoWeek(day: number): number {
  const { year } = civilDate(day);
  const week = (d: number, y: number) => {
    const ordinal = d - civilDay(y, 1, 1) + 1;
    const isoWeekday = ((weekdayOf(d) + 6) % 7) + 1;
    return Math.floor((ordinal - isoWeekday + 10) / 7);
  };
  const w = week(day, year);
  if (w < 1) return week(civilDay(year - 1, 12, 28), year - 1);
  // 28 December is always in the last week of its year.
  if (w > week(civilDay(year, 12, 28), year)) return 1;
  return w;
}

/**
 * The ISO 8601 week of a civil day, or undefined when that week belongs to the year before or
 * after the year of the day (early January in week 52 or 53, late December in week 1). There the
 * text of System 2 (18.17.7.345, "[ISO 8601]") and its example disagree:
 * `WEEKNUM(DATE(2006,1,1),21)` "results in 1", and ISO 8601 puts that Sunday in week 52 of 2005.
 */
export function weekOfOwnYear(day: number): number | undefined {
  const { month } = civilDate(day);
  const week = isoWeek(day);
  return (month === 1 && week >= 52) || (month === 12 && week === 1) ? undefined : week;
}

function weekday(env: CalendarEnv | undefined): FunctionEntry {
  return calendarEntry('WEEKDAY', { min: 1, max: 2, kind: ONE }, env, (args, context, env) => {
    const stop = argumentStop(args);
    if (stop) return stop;
    const day = dayArg(args[0], env, context, 'WEEKDAY', 'trunc', true);
    if (typeof day !== 'number') return day;
    const flag = args.length > 1 ? intArg(args[1], context) : 1;
    if (typeof flag !== 'number') return flag;
    const wd = weekdayOf(day);
    if (flag === 3) return numberResult((wd + 6) % 7);
    const start = WEEKDAY_START.get(flag);
    if (start === undefined) return NUM;
    return numberResult(((wd - start + 7) % 7) + 1);
  });
}

function weeknum(env: CalendarEnv | undefined): FunctionEntry {
  return calendarEntry('WEEKNUM', { min: 1, max: 2, kind: ONE }, env, (args, context, env) => {
    const stop = argumentStop(args);
    if (stop) return stop;
    const day = dayArg(args[0], env, context, 'WEEKNUM', 'trunc', true);
    if (typeof day !== 'number') return day;
    const flag = args.length > 1 ? intArg(args[1], context) : 1;
    if (typeof flag !== 'number') return flag;
    // In the 1900 date system of Part 4, no day of 1900 has a stated week: January 1 has no
    // stated weekday, and the year has one serial more than its days.
    if (hasGap(env.calendar) && civilDate(day).year === 1900) return notCalculated('WEEKNUM');
    if (flag === 21) {
      const week = weekOfOwnYear(day);
      return week === undefined ? notCalculated('WEEKNUM') : numberResult(week);
    }
    const start = WEEKDAY_START.get(flag);
    if (start === undefined) return NUM;
    const first = civilDay(civilDate(day).year, 1, 1);
    const lead = (weekdayOf(first) - start + 7) % 7;
    return numberResult(Math.floor((day - first + lead) / 7) + 1);
  });
}

/** The week entries of the calendar family, by folded name. */
export function weekEntries(env: CalendarEnv | undefined): [string, FunctionEntry][] {
  return [
    ['WEEKDAY', weekday(env)],
    ['WEEKNUM', weeknum(env)],
  ];
}
