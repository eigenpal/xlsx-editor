/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Serial date-times of the calendar family (server task 4.3): the date systems of ECMA-376
// Part 1, 18.17.4.1, and of Part 4, 15.3.4 for a document of a transitional conformance class.
//
// - A date is a day of the proleptic Gregorian calendar (18.17.4, the note on ISO 8601). The
//   arithmetic here counts civil days from 1970-01-01, exact for every year that a serial of
//   either system can name, with no table and no loop.
// - The 1900 date system of Part 1 has its base date 1899-12-30 (serial 0) and the range
//   -693593 (0001-01-01) to 2958465 (9999-12-31). The 1904 date system has its base date
//   1904-01-01 and the range -695055 to 2957003, in Part 1 and in Part 4 alike.
// - The 1900 date system of Part 4 has the lower limit 1900-01-01 at serial 1 and the same upper
//   limit, 9999-12-31 at 2958465. From 1900-03-01 (serial 61) on, both texts give the same
//   serial. Below it, Part 4 gives 60 serials to the 59 days of January and February 1900: one
//   serial more than the days, at a place that the text does not state. So serial 1 is
//   1900-01-01, serials 2 to 60 have no stated date (`gap`), and the weekday of a day before
//   serial 61 is not stated either (WEEKDAY, 18.17.7.344, refers to a special handling that the
//   text does not give). A serial below the lower limit is invalid (`range`).
// - The time of day is the serial date-time minus its day, the greatest integer that does not
//   exceed it (18.17.4.2). Its parts are read at the precision of a millisecond, the precision
//   of the lexical form of 18.17.4 (at most three decimal places of a second, and the upper
//   limit 23:59:59.999). A time that rounds to the next day stays the last millisecond of its
//   own day.

/** The date system of a workbook (`x:workbookPr/@date1904`, 18.17.4.1). */
export type DateSystem = '1900' | '1904';

/** The conformance class of the document, which selects the text of 18.17.4.1. */
export type Conformance = 'strict' | 'transitional';

/** The calendar of a workbook: its date system and the conformance class of its document. */
export interface Calendar {
  readonly dateSystem: DateSystem;
  readonly conformance: Conformance;
}

/** A date of the proleptic Gregorian calendar. */
export interface CivilDate {
  readonly year: number;
  readonly month: number;
  readonly day: number;
}

/** A day that a calendar cannot give: outside its range, or with no stated date. */
export type NoDay = 'range' | 'gap';

/** The civil day of a date: days from 1970-01-01, for any integer year. */
export function civilDay(year: number, month: number, day: number): number {
  const y = month <= 2 ? year - 1 : year;
  const era = Math.floor(y / 400);
  const yoe = y - era * 400;
  const mp = (month + 9) % 12;
  const doy = Math.floor((153 * mp + 2) / 5) + day - 1;
  const doe = yoe * 365 + Math.floor(yoe / 4) - Math.floor(yoe / 100) + doy;
  return era * 146097 + doe - 719468;
}

/** The date of a civil day. */
export function civilDate(days: number): CivilDate {
  const z = days + 719468;
  const era = Math.floor(z / 146097);
  const doe = z - era * 146097;
  const yoe = Math.floor(
    (doe - Math.floor(doe / 1460) + Math.floor(doe / 36524) - Math.floor(doe / 146096)) / 365
  );
  const doy = doe - (365 * yoe + Math.floor(yoe / 4) - Math.floor(yoe / 100));
  const mp = Math.floor((5 * doy + 2) / 153);
  const day = doy - Math.floor((153 * mp + 2) / 5) + 1;
  const month = mp < 10 ? mp + 3 : mp - 9;
  return { year: yoe + era * 400 + (month <= 2 ? 1 : 0), month, day };
}

/** Whether a year of the proleptic Gregorian calendar has 29 February. */
export const isLeapYear = (year: number): boolean =>
  (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0;

/** The count of days of a month of a year. */
export function daysInMonth(year: number, month: number): number {
  if (month === 2) return isLeapYear(year) ? 29 : 28;
  return month === 4 || month === 6 || month === 9 || month === 11 ? 30 : 31;
}

/** The weekday of a civil day: 0 for Sunday to 6 for Saturday (1970-01-01 is a Thursday). */
export const weekdayOf = (days: number): number => (((days + 4) % 7) + 7) % 7;

/**
 * The civil day of a year, a month and a day of a month that can be out of range: the months
 * count from January of the year, and the days from the first day of that month, in the
 * Gregorian calendar (DATE, 18.17.7.74). Each value is an integer.
 */
export function normalizedDay(year: number, month: number, day: number): number {
  const shift = Math.floor((month - 1) / 12);
  return civilDay(year + shift, month - shift * 12, 1) + day - 1;
}

const BASE_1900 = civilDay(1899, 12, 30);
const BASE_1904 = civilDay(1904, 1, 1);
const FIRST_1900 = civilDay(1900, 1, 1);
const MARCH_1900 = civilDay(1900, 3, 1);
/** The serial of 1900-03-01 in both 1900 date systems. */
export const SERIAL_MARCH_1900 = MARCH_1900 - BASE_1900;

/**
 * Whether a count of days that starts before `day` can cross the days with no stated date: in
 * the 1900 date system of Part 4, the serials before 1900-03-01 have one serial more than their
 * days, so a count of days that reaches below 1900-03-01 is not stated.
 */
export const countReachesGap = (calendar: Calendar, day: number): boolean =>
  hasGap(calendar) && day < MARCH_1900;

/** The first and the last day of a calendar, as serials. */
export function dayRange(calendar: Calendar): { readonly first: number; readonly last: number } {
  if (calendar.dateSystem === '1904') return { first: -695055, last: 2957003 };
  return { first: calendar.conformance === 'strict' ? -693593 : 1, last: 2958465 };
}

/** Whether the calendar has days with no stated date: the 1900 date system of Part 4. */
export const hasGap = (calendar: Calendar): boolean =>
  calendar.dateSystem === '1900' && calendar.conformance === 'transitional';

/** The serial of a civil day, or why the calendar cannot give one. */
export function serialOfDay(calendar: Calendar, days: number): number | NoDay {
  const { first, last } = dayRange(calendar);
  if (calendar.dateSystem === '1904') {
    const serial = days - BASE_1904;
    return serial >= first && serial <= last ? serial : 'range';
  }
  if (hasGap(calendar) && days < MARCH_1900) {
    if (days === FIRST_1900) return 1;
    return days > FIRST_1900 ? 'gap' : 'range';
  }
  const serial = days - BASE_1900;
  return serial >= first && serial <= last ? serial : 'range';
}

/** The civil day of an integer serial, or why the calendar cannot give one. */
export function dayOfSerial(calendar: Calendar, serial: number): number | NoDay {
  const { first, last } = dayRange(calendar);
  if (serial < first || serial > last) return 'range';
  if (calendar.dateSystem === '1904') return serial + BASE_1904;
  if (hasGap(calendar) && serial < SERIAL_MARCH_1900) return serial === 1 ? FIRST_1900 : 'gap';
  return serial + BASE_1900;
}

/**
 * The civil day of an integer serial whose weekday a call reads, or why the calendar cannot give
 * one: in the 1900 date system of Part 4, no day before 1900-03-01 has a stated weekday.
 */
export function weekdayDayOfSerial(calendar: Calendar, serial: number): number | NoDay {
  if (hasGap(calendar) && serial >= dayRange(calendar).first && serial < SERIAL_MARCH_1900)
    return 'gap';
  return dayOfSerial(calendar, serial);
}

/** Whether the day of a serial date-time is in the range of the calendar. */
export function inRange(calendar: Calendar, serial: number): boolean {
  const { first, last } = dayRange(calendar);
  const day = Math.floor(serial);
  return day >= first && day <= last;
}

/** The milliseconds of a day. */
export const DAY_MS = 86_400_000;

/**
 * The time of day of a serial date-time, in milliseconds from midnight (18.17.4.2), rounded to
 * the millisecond and kept in its own day.
 */
export function timeOfDayMs(serial: number): number {
  const ms = Math.round((serial - Math.floor(serial)) * DAY_MS);
  return ms >= DAY_MS ? DAY_MS - 1 : ms;
}
