/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.4.1, 18.17.4.2 and 18.2.28 (x:workbookPr,
// CT_WorkbookPr), and Part 4, 15.3.4. Convert dates to contiguous
// days before subtracting them. Only the boundary uses workbook serials.
import {
  civilDate,
  civilDay,
  dayRange,
  dayOfSerial,
  serialOfDay,
  daysInMonth,
  isLeapYear,
  type Calendar,
} from '../calendar/serial';
export { isLeapYear, daysInMonth };

/** A calendar date: a year, a month from 1 to 12, and a day from 1 to 31. */
export interface CivilDate {
  readonly y: number;
  readonly m: number;
  readonly d: number;
}

/** One date system of 18.17.4.1. The internal days use the strict origin. */
export interface DateSystem {
  readonly first: number;
  readonly last: number;
  readonly calendar: Calendar;
  civil(serial: number): CivilDate;
  serial(date: CivilDate): number;
  input(serial: number): number | 'gap' | 'range';
  output(day: number): number | 'gap' | 'range';
}

function system(calendar: Calendar): DateSystem {
  const offset = calendar.dateSystem === '1900' ? civilDay(1899, 12, 30) : civilDay(1904, 1, 1);
  return {
    ...dayRange(calendar),
    calendar,
    civil(day) {
      const { year: y, month: m, day: d } = civilDate(day + offset);
      return { y, m, d };
    },
    serial(date) {
      return civilDay(date.y, date.m, date.d) - offset;
    },
    input(serial) {
      const day = dayOfSerial(calendar, Math.floor(serial));
      return typeof day === 'number' ? day - offset : day;
    },
    output(day) {
      return serialOfDay(calendar, day + offset);
    },
  };
}

export const SYSTEM_1900 = system({ dateSystem: '1900', conformance: 'strict' });
export const SYSTEM_1904 = system({ dateSystem: '1904', conformance: 'strict' });
const transitional = system({ dateSystem: '1900', conformance: 'transitional' });

export function datesFor(options: { readonly date1904?: boolean; readonly calendar?: Calendar }) {
  if (!options.calendar) return options.date1904 ? SYSTEM_1904 : SYSTEM_1900;
  if (options.calendar.dateSystem === '1904') return SYSTEM_1904;
  return options.calendar.conformance === 'transitional' ? transitional : SYSTEM_1900;
}

/** Whether a date is the last day of its month. */
export const isMonthEnd = (date: CivilDate): boolean => date.d === daysInMonth(date.y, date.m);

/**
 * The date `months` months after `date` (before it when negative), on the same day, or on the last
 * day of the target month when that month is shorter. With `end`, it is the last day.
 */
export function addMonths(date: CivilDate, months: number, end: boolean): CivilDate {
  const index = date.y * 12 + (date.m - 1) + months;
  const y = Math.floor(index / 12);
  const m = index - y * 12 + 1;
  const last = daysInMonth(y, m);
  return { y, m, d: end ? last : Math.min(date.d, last) };
}
