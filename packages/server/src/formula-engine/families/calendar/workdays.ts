/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Working days of the calendar family (server task 4.3): NETWORKDAYS (ECMA-376 Part 1,
// 18.17.7.226), NETWORKDAYS.INTL (18.17.7.227), WORKDAY (18.17.7.347) and WORKDAY.INTL
// (18.17.7.348).
//
// - The day of a start or an end date is its floor (18.17.4.2); WORKDAY truncates its start and
//   its offset toward zero, as its subclauses state. A date out of the range of the calendar is
//   `#NUM!`, and so is a result of WORKDAY.
// - The weekend is Saturday and Sunday, or a number or a string of the tables of the INTL
//   subclauses: a string of seven `0` and `1`, from Monday, where `1` is a weekend day. The
//   subclauses state no result for another weekend, such as 0, 8, 18 or `"000001"`, and none for
//   a WORKDAY.INTL whose weekend is all seven days: each is not calculated. A logical weekend is
//   its number (`fixtures/calculated.json`: `TruePlusOne`). A weekend number with a fraction is
//   not calculated: the subclauses truncate the offset and not the weekend. An empty weekend, as
//   the INTL syntax allows, is the omitted one. A weekend of several cells or items is not
//   calculated: no text states whether it is one value (18.17.2.4) or an error.
// - Holidays are a reference, an array, or one value. A number is a date, its floor. An empty
//   argument or value is no holiday. A text of an array or of one value is a date text
//   (`text-dates.ts`): the examples of the subclauses give `{"2006/1/2","2006/1/16"}`. A text of
//   a cell and a logical value are not calculated: the subclauses take cells "that contain the
//   dates", and do not state whether another cell is no holiday or an error. An error stops the call. A holiday out of the range of
//   the calendar is `#NUM!` for WORKDAY, as its subclauses state, and is not calculated for
//   NETWORKDAYS, whose subclauses do not state it.
// - The work is fixed for the dates and the offset, whatever their distance: whole weeks count
//   by multiplication, and each holiday is one step to read, then sorted and searched. A
//   WORKDAY with holidays moves past each holiday at most once.
// - A count or a move that reaches the days with no stated weekday (`serial.ts`) is refused.
import {
  numberResult,
  toNumber,
  type OperandValue,
  type Stop,
} from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import type { ArgumentKind, FunctionArg, FunctionContext, FunctionEntry } from '../../functions';
import { dayArg, intArg } from './args';
import { countReachesGap, dayOfSerial, dayRange, serialOfDay, weekdayOf } from './serial';
import { NUM, argumentStop, calendarEntry, noDay, notCalculated, type CalendarEnv } from './shared';
import { dateTimeArg } from './text-dates';

/** A weekend: for each weekday from Sunday (0), whether it is a weekend day. */
type Weekend = readonly boolean[];

const SATURDAY_SUNDAY: Weekend = [true, false, false, false, false, false, true];

/** The weekend of a weekend number of the INTL tables, or undefined. */
function weekendOfNumber(n: number): Weekend | undefined {
  const days = [false, false, false, false, false, false, false];
  if (n >= 1 && n <= 7) {
    // 1 is Saturday and Sunday, 2 Sunday and Monday, …, 7 Friday and Saturday.
    days[(n + 5) % 7] = true;
    days[(n + 6) % 7] = true;
    return days;
  }
  if (n >= 11 && n <= 17) {
    // 11 is Sunday only, …, 17 Saturday only.
    days[n - 11] = true;
    return days;
  }
  return undefined;
}

/**
 * The one value of a weekend argument, or undefined for a value of several cells or items. The
 * parameter takes several values, so that a range is not cut to its implicit intersection.
 */
function weekendValue(arg: StackValue, context: FunctionContext) {
  if (arg.kind === 'array') return arg.rows * arg.cols === 1 ? arg.items[0] : undefined;
  if (arg.kind !== 'reference') return arg;
  const [area, more] = arg.areas;
  if (!area || more || area.top !== area.bottom || area.left !== area.right) return undefined;
  return context.references?.scalar(arg);
}

/** The weekend of the weekend argument of an INTL call, or the value that stops it. */
function weekendArg(
  arg: FunctionArg | undefined,
  context: FunctionContext,
  name: string
): { readonly weekend: Weekend } | Stop {
  if (arg === undefined || arg === null) return { weekend: SATURDAY_SUNDAY };
  const value = weekendValue(arg, context);
  if (value === undefined) return notCalculated(name);
  if (value.kind === 'string') {
    context.counter.step(value.text.length);
    if (value.text.length !== 7) return notCalculated(name);
    const days = [false, false, false, false, false, false, false];
    for (let i = 0; i < 7; i += 1) {
      const c = value.text.charCodeAt(i);
      if (c !== 0x30 && c !== 0x31) return notCalculated(name);
      // The string begins with Monday.
      days[(i + 1) % 7] = c === 0x31;
    }
    return { weekend: days };
  }
  if (value.kind === 'unsupported') return value;
  const n = toNumber(value);
  if (typeof n !== 'number') return n;
  if (!Number.isInteger(n)) return notCalculated(name);
  const weekend = weekendOfNumber(n);
  return weekend ? { weekend } : notCalculated(name);
}

/** The working days of a weekend from Sunday, and their count in a week. */
function workdaysOf(weekend: Weekend) {
  const work = weekend.map((w) => !w);
  return { work, perWeek: work.filter(Boolean).length };
}

/** The holidays of a call, as civil days, or the value that stops it. */
function holidaysArg(
  arg: FunctionArg | undefined,
  env: CalendarEnv,
  context: FunctionContext,
  name: string,
  outOfRange: Stop
): { readonly days: number[] } | Stop {
  const out: number[] = [];
  if (arg === undefined || arg === null || arg.kind === 'empty') return { days: out };
  if (arg.kind === 'unsupported' || arg.kind === 'error') return arg;
  const fromCell = arg.kind === 'reference';
  const take = (value: OperandValue): Stop | undefined => {
    switch (value.kind) {
      case 'empty':
        return undefined;
      case 'error':
        return value;
      case 'boolean':
        return notCalculated(name);
      case 'string':
        if (fromCell) return notCalculated(name);
        break;
      case 'number':
        break;
    }
    const v = dateTimeArg(value, env, context.counter, context.now, name);
    if (typeof v !== 'number') return v === NUM ? outOfRange : v;
    const day = dayOfSerial(env.calendar, Math.floor(v));
    if (typeof day !== 'number') return day === 'gap' ? notCalculated(name) : outOfRange;
    out.push(day);
    return undefined;
  };
  if (arg.kind !== 'reference' && arg.kind !== 'array') {
    return take(arg) ?? { days: out };
  }
  let stop: Stop | undefined;
  const unsupported = context.values(arg, (value) => {
    stop = take(value);
    return stop === undefined;
  });
  return unsupported ?? stop ?? { days: out };
}

/** The sorted distinct working-day holidays, each sort comparison one step. */
function workingHolidays(days: number[], work: readonly boolean[], context: FunctionContext) {
  const kept = days.filter((d) => work[weekdayOf(d)]);
  const n = kept.length;
  // A sort reads each holiday about log2(n) times: charge that before it.
  context.counter.step(n * Math.max(1, Math.ceil(Math.log2(n + 1))));
  kept.sort((a, b) => a - b);
  const distinct: number[] = [];
  for (const d of kept) if (distinct[distinct.length - 1] !== d) distinct.push(d);
  return distinct;
}

/** The count of sorted values in [lo, hi], by two binary searches, each one step a probe. */
function countIn(sorted: readonly number[], lo: number, hi: number, context: FunctionContext) {
  const bound = (x: number, strict: boolean) => {
    let a = 0;
    let b = sorted.length;
    while (a < b) {
      context.counter.step();
      const mid = (a + b) >> 1;
      if (strict ? sorted[mid]! <= x : sorted[mid]! < x) a = mid + 1;
      else b = mid;
    }
    return a;
  };
  return lo > hi ? 0 : bound(hi, true) - bound(lo, false);
}

/** The working days from `lo` to `hi` inclusive, before holidays. */
function workdaysBetween(lo: number, hi: number, work: readonly boolean[], perWeek: number) {
  if (lo > hi) return 0;
  const n = hi - lo + 1;
  const weeks = Math.floor(n / 7);
  let count = weeks * perWeek;
  for (let d = lo + weeks * 7; d <= hi; d += 1) if (work[weekdayOf(d)]) count += 1;
  return count;
}

/** The civil day `count` working days after (or before, for a negative count) `from`. */
function moveWorkdays(from: number, count: number, work: readonly boolean[], perWeek: number) {
  const step = count > 0 ? 1 : -1;
  let left = Math.abs(count);
  // Whole weeks first: each holds `perWeek` working days.
  const weeks = Math.floor((left - 1) / perWeek);
  let day = from + step * weeks * 7;
  left -= weeks * perWeek;
  while (left > 0) {
    day += step;
    if (work[weekdayOf(day)]) left -= 1;
  }
  return day;
}

/** NETWORKDAYS or NETWORKDAYS.INTL. */
function networkdays(env: CalendarEnv | undefined, name: string, intl: boolean): FunctionEntry {
  const holidaysAt = intl ? 3 : 2;
  const kind = (i: number): ArgumentKind => (i >= 2 ? 'many' : 'one');
  return calendarEntry(
    name,
    { min: 2, max: holidaysAt + 1, empty: 2, kind },
    env,
    (args, context, env): StackValue => {
      const stop = argumentStop(args);
      if (stop) return stop;
      const start = dayArg(args[0], env, context, name, 'floor');
      if (typeof start !== 'number') return start;
      const end = dayArg(args[1], env, context, name, 'floor');
      if (typeof end !== 'number') return end;
      const read = intl ? weekendArg(args[2], context, name) : { weekend: SATURDAY_SUNDAY };
      if ('kind' in read) return read;
      const days = holidaysArg(args[holidaysAt], env, context, name, notCalculated(name));
      if ('kind' in days) return days;
      const lo = Math.min(start, end);
      const hi = Math.max(start, end);
      if (countReachesGap(env.calendar, lo)) return notCalculated(name);
      const { work, perWeek } = workdaysOf(read.weekend);
      const holidays = workingHolidays(days.days, work, context);
      const count = workdaysBetween(lo, hi, work, perWeek) - countIn(holidays, lo, hi, context);
      return numberResult(start > end ? -count : count);
    }
  );
}

/** WORKDAY or WORKDAY.INTL. */
function workday(env: CalendarEnv | undefined, name: string, intl: boolean): FunctionEntry {
  const holidaysAt = intl ? 3 : 2;
  const kind = (i: number): ArgumentKind => (i >= 2 ? 'many' : 'one');
  return calendarEntry(
    name,
    { min: 2, max: holidaysAt + 1, empty: 2, kind },
    env,
    (args, context, env): StackValue => {
      const stop = argumentStop(args);
      if (stop) return stop;
      const start = dayArg(args[0], env, context, name, 'trunc');
      if (typeof start !== 'number') return start;
      const offset = intArg(args[1], context);
      if (typeof offset !== 'number') return offset;
      const read = intl ? weekendArg(args[2], context, name) : { weekend: SATURDAY_SUNDAY };
      if ('kind' in read) return read;
      const { work, perWeek } = workdaysOf(read.weekend);
      if (perWeek === 0) return notCalculated(name);
      const days = holidaysArg(args[holidaysAt], env, context, name, NUM);
      if ('kind' in days) return days;
      if (offset === 0) return numberResult(serialOfDay(env.calendar, start) as number);
      // A move of more working days than the calendar has days leaves its range.
      const { first, last } = dayRange(env.calendar);
      if (Math.abs(offset) > last - first) return NUM;
      const holidays = workingHolidays(days.days, work, context);
      let day = moveWorkdays(start, offset, work, perWeek);
      // Each pass moves past the holidays that the last move crossed: at most once each.
      let crossed = 0;
      for (;;) {
        const lo = offset > 0 ? start + 1 : day;
        const hi = offset > 0 ? day : start - 1;
        const now = countIn(holidays, lo, hi, context);
        if (now === crossed) break;
        day = moveWorkdays(day, (offset > 0 ? 1 : -1) * (now - crossed), work, perWeek);
        crossed = now;
      }
      if (countReachesGap(env.calendar, Math.min(start, day))) return notCalculated(name);
      const serial = serialOfDay(env.calendar, day);
      return typeof serial === 'number' ? numberResult(serial) : noDay(name, serial);
    }
  );
}

/** The working-day entries of the calendar family, by folded name. */
export function workdayEntries(env: CalendarEnv | undefined): [string, FunctionEntry][] {
  return [
    ['NETWORKDAYS', networkdays(env, 'NETWORKDAYS', false)],
    ['NETWORKDAYS.INTL', networkdays(env, 'NETWORKDAYS.INTL', true)],
    ['WORKDAY', workday(env, 'WORKDAY', false)],
    ['WORKDAY.INTL', workday(env, 'WORKDAY.INTL', true)],
  ];
}
