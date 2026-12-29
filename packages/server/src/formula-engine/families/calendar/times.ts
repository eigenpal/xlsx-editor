/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Times of the calendar family (server task 4.3): TIME (ECMA-376 Part 1, 18.17.7.323), TIMEVALUE
// (18.17.7.324), HOUR (18.17.7.144), MINUTE (18.17.7.214) and SECOND (18.17.7.287).
//
// - TIME truncates each argument toward zero. Each must then be from 0 to 32767, or the call is
//   `#NUM!`. The seconds of the time, modulo one day, divided by 86,400, give a serial time of
//   at least 0 and below 1.
// - HOUR, MINUTE and SECOND read the time of day of a serial date-time, its integer part ignored
//   (18.17.4.2), or of a date or time text, at the millisecond (`serial.ts`). SECOND gives the
//   second that runs at that time, with no other rounding: 18.17.4.2 has 23:59:59 as the last
//   instant of 0.99999999. TEXT rounds the seconds that it shows (`text/format.ts`). A serial date-time
//   whose day is out of the range of the calendar is `#NUM!` (each subclause states it). Day 0
//   is in range for these three calls also in the 1900 date system of Part 4, 15.3.4, whose
//   lower limit is serial 1: that subclause names the base date as serial 0, and the examples
//   of the three subclauses read `0` and `TIME(22,56,34)` as times of day.
import { numberResult } from '../../../formula/formula-values';
import type { FunctionEntry } from '../../functions';
import { ONE } from '../../functions/table';
import { intArg, serialArg } from './args';
import { inRange, timeOfDayMs } from './serial';
import { NUM, argumentStop, calendarEntry, one, type CalendarEnv } from './shared';
import { timeValueOf } from './text-dates';

/** The largest hour, minute or second argument of TIME. */
const TIME_PART_MAX = 32767;

function time(env: CalendarEnv | undefined): FunctionEntry {
  return calendarEntry('TIME', { min: 3, max: 3, kind: ONE }, env, (args, context) => {
    const stop = argumentStop(args);
    if (stop) return stop;
    const parts: number[] = [];
    for (const arg of args) {
      const n = intArg(arg, context);
      if (typeof n !== 'number') return n;
      if (n < 0 || n > TIME_PART_MAX) return NUM;
      parts.push(n);
    }
    const [h, m, s] = parts as [number, number, number];
    return numberResult(((h * 3600 + m * 60 + s) % 86400) / 86400);
  });
}

function timeValue(env: CalendarEnv | undefined): FunctionEntry {
  return calendarEntry('TIMEVALUE', { min: 1, max: 1, kind: ONE }, env, (args, context, env) => {
    const v = timeValueOf(one(args[0])!, env, context.counter);
    return typeof v === 'number' ? numberResult(v) : v;
  });
}

/** HOUR, MINUTE or SECOND: one part of the time of day of a serial date-time or a text. */
function timePart(env: CalendarEnv | undefined, name: string, unitMs: number, modulo: number) {
  return calendarEntry(name, { min: 1, max: 1, kind: ONE }, env, (args, context, env) => {
    const v = serialArg(args[0], env, context, name);
    if (typeof v !== 'number') return v;
    if (Math.floor(v) !== 0 && !inRange(env.calendar, v)) return NUM;
    return numberResult(Math.floor(timeOfDayMs(v) / unitMs) % modulo);
  });
}

/** The time entries of the calendar family, by folded name. */
export function timeEntries(env: CalendarEnv | undefined): [string, FunctionEntry][] {
  return [
    ['TIME', time(env)],
    ['TIMEVALUE', timeValue(env)],
    ['HOUR', timePart(env, 'HOUR', 3_600_000, 24)],
    ['MINUTE', timePart(env, 'MINUTE', 60_000, 60)],
    ['SECOND', timePart(env, 'SECOND', 1000, 60)],
  ];
}
