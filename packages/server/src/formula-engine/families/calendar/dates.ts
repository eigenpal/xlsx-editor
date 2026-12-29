/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Dates of the calendar family (server task 4.3): DATE (ECMA-376 Part 1, 18.17.7.74), DATEVALUE
// (18.17.7.76), DAY (18.17.7.78), MONTH (18.17.7.220), YEAR (18.17.7.351), EDATE (18.17.7.105) and
// EOMONTH (18.17.7.107).
//
// - DATE truncates each argument toward zero. A year of 0–99 in the 1900 date system, or of
//   0–1899 in the 1904 date system, is that year plus 1900; any other year from 0 to 9999 is
//   itself, and a year outside 0–9999 is `#NUM!`. In the 1900 date system of Part 4, a year of
//   100–1899 is refused: the text gives it the year itself, below the lower limit, and its own
//   example gives the year plus 1900. The month and the day count in the Gregorian calendar
//   from January of the year and from the first day of the month, so they can be out of range.
//   A date out of the range of the calendar is `#NUM!`.
// - DAY, MONTH and YEAR read the day of a serial date-time, its fractional part ignored, or a
//   date text. A day out of the range of the calendar is `#NUM!` (each subclause states it).
// - EDATE and EOMONTH move the date of the start a truncated count of months; EDATE keeps its
//   day, or the last day of a shorter month, and EOMONTH gives the last day of the month. A
//   start or a result out of the range of the calendar is `#NUM!`.
// - A day with no stated date (`serial.ts`) is refused.
import { numberResult } from '../../../formula/formula-values';
import type { FunctionEntry } from '../../functions';
import { ONE } from '../../functions/table';
import { dayArg, intArg } from './args';
import {
  NUM,
  argumentStop,
  calendarEntry,
  noDay,
  notCalculated,
  one,
  type CalendarEnv,
} from './shared';
import { civilDate, civilDay, daysInMonth, hasGap, normalizedDay, serialOfDay } from './serial';
import { dateValueOf } from './text-dates';

/** The largest magnitude of a month or a day count that DATE adds exactly. */
const EXACT = 2 ** 40;
/** A month count past which no start date stays in the range of a calendar (10,000 years). */
const MONTHS_PAST_RANGE = 120_000;

/** The year that DATE names for a truncated year argument, or why there is none. */
function dateYear(env: CalendarEnv, year: number, name: string) {
  if (year < 0 || year > 9999) return NUM;
  if (env.calendar.dateSystem === '1904') return year < 1900 ? year + 1900 : year;
  if (year < 100) return year + 1900;
  // Part 4 gives a 1900 date system with no day before 1900; its text and its example disagree.
  if (hasGap(env.calendar) && year < 1900) return notCalculated(name);
  return year;
}

function date(env: CalendarEnv | undefined): FunctionEntry {
  return calendarEntry('DATE', { min: 3, max: 3, kind: ONE }, env, (args, context, env) => {
    const stop = argumentStop(args);
    if (stop) return stop;
    const parts: number[] = [];
    for (const arg of args) {
      const n = intArg(arg, context);
      if (typeof n !== 'number') return n;
      parts.push(n);
    }
    const [y, m, d] = parts as [number, number, number];
    const year = dateYear(env, y, 'DATE');
    if (typeof year !== 'number') return year;
    if (Math.abs(m) >= EXACT || Math.abs(d) >= EXACT) return notCalculated('DATE');
    const serial = serialOfDay(env.calendar, normalizedDay(year, m, d));
    return typeof serial === 'number' ? numberResult(serial) : noDay('DATE', serial);
  });
}

/** DAY, MONTH or YEAR: one part of the date of a serial date-time or a date text. */
function datePart(env: CalendarEnv | undefined, name: string, part: 'day' | 'month' | 'year') {
  return calendarEntry(name, { min: 1, max: 1, kind: ONE }, env, (args, context, env) => {
    const day = dayArg(args[0], env, context, name, 'floor');
    if (typeof day !== 'number') return day;
    return numberResult(civilDate(day)[part]);
  });
}

function dateValue(env: CalendarEnv | undefined): FunctionEntry {
  return calendarEntry('DATEVALUE', { min: 1, max: 1, kind: ONE }, env, (args, context, env) => {
    const v = dateValueOf(one(args[0])!, env, context.counter, context.now, 'DATEVALUE');
    return typeof v === 'number' ? numberResult(v) : v;
  });
}

/** EDATE or EOMONTH: the date a count of months from the date of the start. */
function monthShift(env: CalendarEnv | undefined, name: string, endOfMonth: boolean) {
  return calendarEntry(name, { min: 2, max: 2, kind: ONE }, env, (args, context, env) => {
    const stop = argumentStop(args);
    if (stop) return stop;
    const day = dayArg(args[0], env, context, name, 'floor');
    if (typeof day !== 'number') return day;
    const months = intArg(args[1], context);
    if (typeof months !== 'number') return months;
    if (Math.abs(months) > MONTHS_PAST_RANGE) return NUM;
    const start = civilDate(day);
    const total = start.year * 12 + (start.month - 1) + months;
    const year = Math.floor(total / 12);
    const month = total - year * 12 + 1;
    if (year < 1 || year > 9999) return NUM;
    const last = daysInMonth(year, month);
    const target = civilDay(year, month, endOfMonth ? last : Math.min(start.day, last));
    const serial = serialOfDay(env.calendar, target);
    return typeof serial === 'number' ? numberResult(serial) : noDay(name, serial);
  });
}

/** The date entries of the calendar family, by folded name. */
export function dateEntries(env: CalendarEnv | undefined): [string, FunctionEntry][] {
  return [
    ['DATE', date(env)],
    ['DATEVALUE', dateValue(env)],
    ['DAY', datePart(env, 'DAY', 'day')],
    ['MONTH', datePart(env, 'MONTH', 'month')],
    ['YEAR', datePart(env, 'YEAR', 'year')],
    ['EDATE', monthShift(env, 'EDATE', false)],
    ['EOMONTH', monthShift(env, 'EOMONTH', true)],
  ];
}
