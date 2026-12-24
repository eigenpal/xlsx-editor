/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Date and time text of the calendar family (server task 4.3).
//
// - The lexical forms of ECMA-376 Part 1, 18.17.4 read the same in every locale: a calendar
//   date `YYYY-MM-DD`, a time of day `hh:mm`, `hh:mm:ss` or `hh:mm:ss.s…` with a full stop, and
//   a date and a time joined by `T`. The family reads these itself, with the ASCII spaces around
//   them ignored (the example `TIMEVALUE("10:02:34 ")` of 18.17.7.324). A text of this shape
//   that names no date or time, such as `1900-02-29` or `24:00`, does not represent one.
// - Any other date or time format depends on the locale (DATEVALUE, 18.17.7.76: "any supported
//   date and/or time format"). Only an explicit reader of the caller reads it
//   (`CalendarOptions.readDateText`). The reader runs first; it can give a date (with or without
//   its year), a time, both, `invalid`, or `ambiguous`, or leave the text to the family. With no
//   reader, or a text that it leaves, such a text is `text-conversion`. A text that is empty, or
//   only letters, or only digits where a date text is required, names no date in any locale:
//   `#VALUE!`.
// - A date text with no year takes the year of the now of the run (18.17.7.76); with no now it
//   is `no-clock`. The engine reads no clock.
// - Each code unit of a text that the family reads is one step, before it is read.
import {
  toNumber,
  unsupported,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../../formula/formula-values';
import type { RunCounter } from '../../engine-limits';
import { NUM, VALUE, noDay, type CalendarEnv } from './shared';
import {
  DAY_MS,
  SERIAL_MARCH_1900,
  civilDate,
  civilDay,
  daysInMonth,
  dayOfSerial,
  serialOfDay,
  type DateSystem,
} from './serial';

/** A date or a time that a text names. */
export interface DateTextValue {
  /** A calendar date. With no `year`, the year of the now of the run. */
  readonly date?: { readonly year?: number; readonly month: number; readonly day: number };
  /** A time of day: integer hours 0–23 and minutes 0–59, and seconds from 0 to below 60. */
  readonly time?: { readonly hours: number; readonly minutes: number; readonly seconds: number };
}

/** What a reader of an explicit locale gives for a text. */
export type DateTextReading = DateTextValue | 'invalid' | 'ambiguous';

/** A reader of an explicit locale: undefined leaves the text to the family. */
export type DateTextReader = (text: string) => DateTextReading | undefined;

/** The reading of a text, or `unknown` for a text that depends on a locale that nobody gave. */
type Reading = DateTextValue | 'invalid' | 'unknown';

const isDigit = (c: number) => c >= 0x30 && c <= 0x39;
const isLetter = (c: number) => (c >= 0x41 && c <= 0x5a) || (c >= 0x61 && c <= 0x7a);

/** The value of `count` ASCII digits of `text` at `at`, or -1. */
function digits(text: string, at: number, count: number): number {
  if (at + count > text.length) return -1;
  let value = 0;
  for (let i = at; i < at + count; i += 1) {
    const c = text.charCodeAt(i);
    if (!isDigit(c)) return -1;
    value = value * 10 + (c - 0x30);
  }
  return value;
}

/** A time of day of the lexical form at `at` to the end, or undefined when it has another shape. */
function isoTime(text: string, at: number): DateTextValue['time'] | 'invalid' | undefined {
  const hours = digits(text, at, 2);
  const minutes = digits(text, at + 3, 2);
  if (hours < 0 || minutes < 0 || text.charCodeAt(at + 2) !== 0x3a) return undefined;
  let seconds = 0;
  let end = at + 5;
  if (end < text.length) {
    const whole = digits(text, end + 1, 2);
    if (text.charCodeAt(end) !== 0x3a || whole < 0) return undefined;
    seconds = whole;
    end += 3;
    if (end < text.length) {
      if (text.charCodeAt(end) !== 0x2e || end + 1 >= text.length) return undefined;
      let fraction = 0;
      let scale = 1;
      for (let i = end + 1; i < text.length; i += 1) {
        const c = text.charCodeAt(i);
        if (!isDigit(c)) return undefined;
        // Digits past the twelfth cannot change a millisecond; they are read, not added.
        if (scale < 1e12) {
          fraction = fraction * 10 + (c - 0x30);
          scale *= 10;
        }
      }
      seconds += fraction / scale;
    }
  }
  if (hours > 23 || minutes > 59 || seconds >= 60) return 'invalid';
  return { hours, minutes, seconds };
}

/** A text of a lexical form of 18.17.4, `invalid`, or undefined for another shape. */
export function readIsoText(raw: string): DateTextValue | 'invalid' | undefined {
  let a = 0;
  let b = raw.length;
  while (a < b && raw.charCodeAt(a) === 0x20) a += 1;
  while (b > a && raw.charCodeAt(b - 1) === 0x20) b -= 1;
  const text = raw.slice(a, b);
  // A time alone: hh:mm…
  if (text.charCodeAt(2) === 0x3a) {
    const time = isoTime(text, 0);
    return time === 'invalid' || time === undefined ? time : { time };
  }
  const year = digits(text, 0, 4);
  const month = digits(text, 5, 2);
  const day = digits(text, 8, 2);
  if (year < 0 || month < 0 || day < 0) return undefined;
  if (text.charCodeAt(4) !== 0x2d || text.charCodeAt(7) !== 0x2d) return undefined;
  let time: DateTextValue['time'] | 'invalid' | undefined;
  if (text.length > 10) {
    if (text.charCodeAt(10) !== 0x54) return undefined;
    time = isoTime(text, 11);
    if (time === undefined) return undefined;
  }
  // 18.17.4: the earliest date is 0001-01-01.
  if (year < 1 || month < 1 || month > 12 || day < 1 || day > daysInMonth(year, month))
    return 'invalid';
  if (time === 'invalid') return 'invalid';
  return time ? { date: { year, month, day }, time } : { date: { year, month, day } };
}

const isInt = (v: unknown, lo: number, hi: number): v is number =>
  typeof v === 'number' && Number.isInteger(v) && v >= lo && v <= hi;

/** A reading of a caller's reader with each field in its range, or `unknown` when it is not. */
function checked(reading: DateTextReading): Reading {
  if (reading === 'invalid') return 'invalid';
  if (reading === 'ambiguous' || typeof reading !== 'object' || reading === null) return 'unknown';
  const { date, time } = reading;
  if (!date && !time) return 'unknown';
  if (date) {
    if (date.year !== undefined && !isInt(date.year, 1, 9999)) return 'unknown';
    if (!isInt(date.month, 1, 12) || !isInt(date.day, 1, 31)) return 'unknown';
  }
  if (time) {
    const s = time.seconds;
    if (!isInt(time.hours, 0, 23) || !isInt(time.minutes, 0, 59)) return 'unknown';
    if (typeof s !== 'number' || !Number.isFinite(s) || s < 0 || s >= 60) return 'unknown';
  }
  return reading;
}

/** Whether every code unit of a text is in `test` (false for an empty text). */
function every(text: string, test: (c: number) => boolean): boolean {
  if (text.length === 0) return false;
  for (let i = 0; i < text.length; i += 1) if (!test(text.charCodeAt(i))) return false;
  return true;
}

/**
 * The reading of a text: the caller's reader first, then the lexical forms of 18.17.4. `strict`
 * reads an empty text, and a text of only digits, as no date (DATEVALUE, TIMEVALUE).
 */
function readText(text: string, env: CalendarEnv, counter: RunCounter, strict: boolean): Reading {
  counter.step(text.length);
  const given = env.readDateText?.(text);
  if (given !== undefined) return checked(given);
  const iso = readIsoText(text);
  if (iso !== undefined) return iso;
  if (text.length === 0 || every(text, isLetter)) return 'invalid';
  if (strict && every(text, isDigit)) return 'invalid';
  return 'unknown';
}

/** The year of the now of the run, or `no-clock`. */
function yearOfNow(env: CalendarEnv, now: number | undefined): number | Unsupported {
  if (now === undefined || !Number.isFinite(now)) return unsupported('no-clock');
  const day = dayOfSerial(env.calendar, Math.floor(now));
  return typeof day === 'number' ? civilDate(day).year : unsupported('no-clock');
}

/** The serial day of the date of a reading, or why there is none. */
function dateSerial(
  date: NonNullable<DateTextValue['date']>,
  env: CalendarEnv,
  now: number | undefined,
  name: string
): number | Stop {
  let year = date.year;
  if (year === undefined) {
    const y = yearOfNow(env, now);
    if (typeof y !== 'number') return y;
    year = y;
  }
  if (date.day > daysInMonth(year, date.month)) return VALUE;
  const serial = serialOfDay(env.calendar, civilDay(year, date.month, date.day));
  return typeof serial === 'number' ? serial : noDay(name, serial);
}

/** The fraction of a day of a time of day, read at the millisecond. */
function timeFraction(time: NonNullable<DateTextValue['time']>): number {
  const ms = Math.round(((time.hours * 60 + time.minutes) * 60 + time.seconds) * 1000);
  return Math.min(ms, DAY_MS - 1) / DAY_MS;
}

/**
 * The serial date-time of a text of a lexical form of 18.17.4, for a caller that knows only the
 * date system. A text of another shape is undefined. `none` is a text of such a form that names
 * no date or time, a date with no date system, or a date that the caller cannot place: before
 * 1900-03-01, the two texts of the 1900 date system (Part 1, 18.17.4.1, and Part 4, 15.3.4)
 * give other serials. TEXT reads its text value here.
 */
export function isoSerial(
  text: string,
  dateSystem: DateSystem | undefined
): number | 'none' | undefined {
  const reading = readIsoText(text);
  if (reading === undefined) return undefined;
  if (reading === 'invalid') return 'none';
  const time = reading.time ? timeFraction(reading.time) : 0;
  if (!reading.date) return time;
  if (!dateSystem) return 'none';
  const { year, month, day } = reading.date;
  const serial = serialOfDay(
    { dateSystem, conformance: 'strict' },
    civilDay(year as number, month, day)
  );
  if (typeof serial !== 'number') return 'none';
  return dateSystem === '1900' && serial < SERIAL_MARCH_1900 ? 'none' : serial + time;
}

/** The stop of a reading that names no value. */
const readingStop = (reading: 'invalid' | 'unknown'): Stop =>
  reading === 'invalid' ? VALUE : unsupported('text-conversion');

/**
 * The serial date-time of a value in an argument that takes a date or a time (18.17.4: a date or
 * a time provided where a number is expected converts to its serial date-time). A number, a
 * logical value and an empty value convert as in any number context (design D3), and so does a
 * text of ASCII digits. Another text is a date or time text; a text of letters that the reader
 * of the locale leaves is `#VALUE!`, as in D3. A date out of the
 * range of the calendar is `#NUM!`.
 */
export function dateTimeArg(
  value: OperandValue | Unsupported,
  env: CalendarEnv,
  counter: RunCounter,
  now: number | undefined,
  name: string
): number | Stop {
  if (value.kind === 'unsupported') return value;
  if (value.kind !== 'string') return toNumber(value);
  // A text of ASCII digits is a number. A text of letters goes to the reader of the locale, as
  // another text does, and is `#VALUE!` when the reader leaves it, as in a number context.
  const n = toNumber(value);
  if (typeof n === 'number' || (n.kind === 'error' && n.code === '#NUM!')) {
    counter.step(value.text.length);
    return n;
  }
  const reading = readText(value.text, env, counter, false);
  if (typeof reading === 'string') return readingStop(reading);
  const day = reading.date ? dateSerial(reading.date, env, now, name) : 0;
  if (typeof day !== 'number') return day;
  return day + (reading.time ? timeFraction(reading.time) : 0);
}

/** The value of a text argument of DATEVALUE (18.17.7.76): its date, with its time ignored. */
export function dateValueOf(
  value: OperandValue | Unsupported,
  env: CalendarEnv,
  counter: RunCounter,
  now: number | undefined,
  name: string
): number | Stop {
  if (value.kind === 'unsupported' || value.kind === 'error') return value;
  // date-time-string is text: another value does not represent a date.
  if (value.kind !== 'string') return VALUE;
  const reading = readText(value.text, env, counter, true);
  if (typeof reading === 'string') return readingStop(reading);
  // A time alone is 0, so that a date addition ignores it.
  if (!reading.date) return 0;
  const day = dateSerial(reading.date, env, now, name);
  // A date out of the range of the calendar is #VALUE! for DATEVALUE.
  return day === NUM ? VALUE : day;
}

/** The value of a text argument of TIMEVALUE (18.17.7.324): its time, with its date ignored. */
export function timeValueOf(
  value: OperandValue | Unsupported,
  env: CalendarEnv,
  counter: RunCounter
): number | Stop {
  if (value.kind === 'unsupported' || value.kind === 'error') return value;
  if (value.kind !== 'string') return VALUE;
  const reading = readText(value.text, env, counter, true);
  if (typeof reading === 'string') return readingStop(reading);
  return reading.time ? timeFraction(reading.time) : 0;
}
