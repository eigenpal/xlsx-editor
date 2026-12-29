/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Spans between two dates of the calendar family (server task 4.3): DATEDIF (ECMA-376 Part 1,
// 18.17.7.75), DAYS360 (18.17.7.79) and YEARFRAC (18.17.7.352).
//
// - DATEDIF truncates both dates toward zero. A date out of the range of the calendar, a start
//   on or after the end, or a unit outside the table is `#NUM!`. The unit is text, compared
//   without ASCII case, as `=` compares two texts (`fixtures/calculated.json`: `TextEqualCase`).
//   - "Y" and "M" count the complete years and months; "D" counts the days.
//   - "MD": the days of the end minus the days of the start when that is not negative.
//     Otherwise the months, which the difference needs to borrow days, "are ignored", and the
//     call is refused.
//   - "YM": the months of the end minus the months of the start, modulo 12, when the day of the
//     end is not before the day of the start. Otherwise "the days ... are ignored" and "complete
//     months" give two values, and the call is refused.
//   - "YD": the days from the month and day of the start, in the last year that keeps them on or
//     before the end, to the end. A start on 29 February in a year that has none is refused.
// - DAYS360 reads the day of each date (18.17.4.2) and counts twelve months of 30 days, by the
//   rules of the subclause, as written: the U.S. method changes a start on the 31st to the 30th,
//   and an end on the 31st to the 1st of the next month when the start is before the 30th, or to
//   the 30th otherwise; the European method changes each 31st to the 30th. An empty method is
//   FALSE.
// - YEARFRAC truncates each argument toward zero. A basis outside 0–4 is `#NUM!`, and so is a
//   date out of the range of the calendar. The order of the dates does not change the value.
//   - Bases 0 and 4 adjust each date by the rules of the subclause, as written, and divide the
//     30/360 days by 360.
//   - Basis 1: the subclause gives two lengths of the year. One is 366 days when the span holds a
//     29 February and 365 days otherwise. The other is the average length of the years that the
//     span crosses, "regardless of where the start and end dates fall". For a span of more than
//     one year, the example from 2004-03-01 to 2006-03-01 uses the average. For a span of at
//     most one year, no example separates the two: a span where they differ is refused, such as
//     2004-03-01 to 2004-06-01 (365 or 366) and 2003-12-31 to 2004-03-01 (366 or 365.5).
//   - Bases 2 and 3 divide the days by 360 and by 365.
// - A count of days that reaches the days with no stated date (`serial.ts`) is refused.
import {
  asciiUpper,
  numberResult,
  toLogical,
  toText,
  type OperandValue,
} from '../../../formula/formula-values';
import type { FunctionEntry } from '../../functions';
import { ONE } from '../../functions/table';
import { dayArg, intArg } from './args';
import { civilDate, civilDay, countReachesGap, isLeapYear, type CivilDate } from './serial';
import { NUM, argumentStop, calendarEntry, notCalculated, one, type CalendarEnv } from './shared';

/** Whether the month and day of `a` come before those of `b`. */
const before = (a: CivilDate, b: CivilDate) =>
  a.month < b.month || (a.month === b.month && a.day < b.day);

function datedif(env: CalendarEnv | undefined): FunctionEntry {
  return calendarEntry('DATEDIF', { min: 3, max: 3, kind: ONE }, env, (args, context, env) => {
    const stop = argumentStop(args);
    if (stop) return stop;
    const start = dayArg(args[0], env, context, 'DATEDIF', 'trunc');
    if (typeof start !== 'number') return start;
    const end = dayArg(args[1], env, context, 'DATEDIF', 'trunc');
    if (typeof end !== 'number') return end;
    const given = one(args[2]) as OperandValue;
    const text = toText(given, context.counter);
    if (typeof text !== 'string') return text;
    // A number counted its digits as it converted; a text counts its code units here.
    if (given.kind === 'string') context.counter.step(text.length);
    const unit = asciiUpper(text);
    if (start >= end) return NUM;
    const s = civilDate(start);
    const e = civilDate(end);
    switch (unit) {
      case 'Y':
        return numberResult(e.year - s.year - (before(e, s) ? 1 : 0));
      case 'M':
        return numberResult((e.year - s.year) * 12 + e.month - s.month - (e.day < s.day ? 1 : 0));
      case 'D':
        if (countReachesGap(env.calendar, start)) return notCalculated('DATEDIF');
        return numberResult(end - start);
      case 'MD':
        if (e.day < s.day) return notCalculated('DATEDIF');
        return numberResult(e.day - s.day);
      case 'YM':
        if (e.day < s.day) return notCalculated('DATEDIF');
        return numberResult((e.month - s.month + 12) % 12);
      case 'YD': {
        const year = before(e, s) ? e.year - 1 : e.year;
        if (s.month === 2 && s.day === 29 && !isLeapYear(year)) return notCalculated('DATEDIF');
        const from = civilDay(year, s.month, s.day);
        if (countReachesGap(env.calendar, from)) return notCalculated('DATEDIF');
        return numberResult(end - from);
      }
      default:
        return NUM;
    }
  });
}

/** The 30/360 days from `s` to `e`, with each day as the method gives it. */
const days360 = (s: CivilDate, sd: number, e: CivilDate, ed: number, em = e.month, ey = e.year) =>
  (ey - s.year) * 360 + (em - s.month) * 30 + (ed - sd);

function days360Entry(env: CalendarEnv | undefined): FunctionEntry {
  return calendarEntry(
    'DAYS360',
    { min: 2, max: 3, empty: 2, kind: ONE },
    env,
    (args, context, env) => {
      const stop = argumentStop(args);
      if (stop) return stop;
      const start = dayArg(args[0], env, context, 'DAYS360', 'floor');
      if (typeof start !== 'number') return start;
      const end = dayArg(args[1], env, context, 'DAYS360', 'floor');
      if (typeof end !== 'number') return end;
      const flag =
        args.length > 2 && args[2] !== null ? toLogical(one(args[2]) as OperandValue) : false;
      if (typeof flag !== 'boolean') return flag;
      const s = civilDate(start);
      const e = civilDate(end);
      const sd = s.day === 31 ? 30 : s.day;
      if (flag) return numberResult(days360(s, sd, e, e.day === 31 ? 30 : e.day));
      if (e.day !== 31) return numberResult(days360(s, sd, e, e.day));
      if (sd >= 30) return numberResult(days360(s, sd, e, 30));
      // The end moves to the 1st of the next month.
      const next = e.month === 12 ? { m: 1, y: e.year + 1 } : { m: e.month + 1, y: e.year };
      return numberResult(days360(s, sd, e, 1, next.m, next.y));
    }
  );
}

/** The 30/360 days of YEARFRAC basis 0 (U.S.) or 4 (European), with the rules as written. */
function yearfrac360(s: CivilDate, e: CivilDate, european: boolean): number {
  const febS = s.month === 2 && (s.day === 28 || s.day === 29);
  const febE = e.month === 2 && (e.day === 28 || e.day === 29);
  let sd = febS ? 30 : s.day;
  let ed = febE ? 30 : e.day;
  if (sd === 31) sd = 30;
  if (ed === 31 && (european || !febS)) ed = 30;
  return days360(s, sd, e, ed);
}

/** Whether the span from `start` to `end` holds a 29 February. */
function holdsLeapDay(start: number, end: number): boolean {
  // The first 29 February on or after the start is at most eight years later (1896 to 1904).
  const { year } = civilDate(start);
  for (let y = year; y <= year + 8; y += 1) {
    if (!isLeapYear(y)) continue;
    const day = civilDay(y, 2, 29);
    if (day >= start) return day <= end;
  }
  return false;
}

/**
 * The length of the year of YEARFRAC basis 1 for the span from `start` to `end`, or undefined
 * when the two lengths of the subclause differ and no example selects one.
 */
function actualYear(start: number, end: number): number | undefined {
  const s = civilDate(start);
  const e = civilDate(end);
  // The days of the years from the first to the last, over their count.
  const years = e.year - s.year + 1;
  const average = (civilDay(e.year + 1, 1, 1) - civilDay(s.year, 1, 1)) / years;
  // At most one year: the same year, or the next year on or before the month and day of the start.
  const withinYear = e.year === s.year || (e.year === s.year + 1 && !before(s, e));
  if (!withinYear) return average;
  return average === (holdsLeapDay(start, end) ? 366 : 365) ? average : undefined;
}

function yearfrac(env: CalendarEnv | undefined): FunctionEntry {
  return calendarEntry(
    'YEARFRAC',
    { min: 2, max: 3, empty: 2, kind: ONE },
    env,
    (args, context, env) => {
      const stop = argumentStop(args);
      if (stop) return stop;
      const a = dayArg(args[0], env, context, 'YEARFRAC', 'trunc');
      if (typeof a !== 'number') return a;
      const b = dayArg(args[1], env, context, 'YEARFRAC', 'trunc');
      if (typeof b !== 'number') return b;
      const basis = args.length > 2 && args[2] !== null ? intArg(args[2], context) : 0;
      if (typeof basis !== 'number') return basis;
      if (basis < 0 || basis > 4) return NUM;
      const start = Math.min(a, b);
      const end = Math.max(a, b);
      if (basis === 0 || basis === 4)
        return numberResult(yearfrac360(civilDate(start), civilDate(end), basis === 4) / 360);
      if (countReachesGap(env.calendar, start)) return notCalculated('YEARFRAC');
      if (start === end) return numberResult(0);
      const days = end - start;
      if (basis === 2) return numberResult(days / 360);
      if (basis === 3) return numberResult(days / 365);
      const year = actualYear(start, end);
      return year === undefined ? notCalculated('YEARFRAC') : numberResult(days / year);
    }
  );
}

/** The span entries of the calendar family, by folded name. */
export function spanEntries(env: CalendarEnv | undefined): [string, FunctionEntry][] {
  return [
    ['DATEDIF', datedif(env)],
    ['DAYS360', days360Entry(env)],
    ['YEARFRAC', yearfrac(env)],
  ];
}
