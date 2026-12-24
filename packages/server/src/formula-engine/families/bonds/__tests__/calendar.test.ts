/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The date systems of ECMA-376 Part 1, 18.17.4.1 and the day counts of 18.17.7.2 and 18.17.7.257.
import { describe, expect, test } from 'bun:test';
import { RunCounter, resolveEngineLimits } from '../../../engine-limits';
import { addMonths, SYSTEM_1900, SYSTEM_1904 } from '../calendar';
import { coupons, days360, normalLength, quasiDates, yearDays } from '../daycount';

const date = (y: number, m: number, d: number) => ({ y, m, d });
const counter = () => new RunCounter(resolveEngineLimits());

describe('date systems', () => {
  test('the base date and the limits of the 1900 system', () => {
    expect(SYSTEM_1900.civil(0)).toEqual(date(1899, 12, 30));
    expect(SYSTEM_1900.civil(1)).toEqual(date(1899, 12, 31));
    expect(SYSTEM_1900.civil(-5)).toEqual(date(1899, 12, 25));
    expect(SYSTEM_1900.civil(2)).toEqual(date(1900, 1, 1));
    // The calendar is proleptic Gregorian: 1900 has no 29 February.
    expect(SYSTEM_1900.civil(61)).toEqual(date(1900, 3, 1));
    expect(SYSTEM_1900.civil(-693593)).toEqual(date(1, 1, 1));
    expect(SYSTEM_1900.civil(2958465)).toEqual(date(9999, 12, 31));
    expect([SYSTEM_1900.first, SYSTEM_1900.last]).toEqual([-693593, 2958465]);
  });

  test('the base date and the limits of the 1904 system', () => {
    expect(SYSTEM_1904.civil(0)).toEqual(date(1904, 1, 1));
    expect(SYSTEM_1904.civil(-695055)).toEqual(date(1, 1, 1));
    expect(SYSTEM_1904.civil(2957003)).toEqual(date(9999, 12, 31));
    expect([SYSTEM_1904.first, SYSTEM_1904.last]).toEqual([-695055, 2957003]);
  });

  test('serial days and dates convert both ways', () => {
    for (const day of [-693593, -1, 0, 59, 60, 61, 39493, 2958465])
      expect(SYSTEM_1900.serial(SYSTEM_1900.civil(day))).toBe(day);
    expect(SYSTEM_1900.serial(date(2008, 2, 15))).toBe(39493);
    expect(SYSTEM_1904.serial(date(2008, 2, 15))).toBe(39493 - 1462);
  });

  test('a month step keeps the day, or takes the last day of a shorter month', () => {
    expect(addMonths(date(2008, 1, 31), 1, false)).toEqual(date(2008, 2, 29));
    expect(addMonths(date(2007, 8, 31), 6, false)).toEqual(date(2008, 2, 29));
    expect(addMonths(date(2008, 2, 29), 12, false)).toEqual(date(2009, 2, 28));
    expect(addMonths(date(2008, 4, 30), -2, true)).toEqual(date(2008, 2, 29));
    expect(addMonths(date(2008, 2, 29), 1, true)).toEqual(date(2008, 3, 31));
    expect(addMonths(date(2008, 1, 15), -13, false)).toEqual(date(2006, 12, 15));
    // 1900 and 2100 are not leap years; 2000 is.
    expect(addMonths(date(1900, 1, 31), 1, false)).toEqual(date(1900, 2, 28));
    expect(addMonths(date(2100, 1, 31), 1, false)).toEqual(date(2100, 2, 28));
    expect(addMonths(date(2000, 1, 31), 1, false)).toEqual(date(2000, 2, 29));
  });
});

describe('day counts', () => {
  test('30/360 of the subclause texts', () => {
    expect(days360(date(2008, 1, 31), date(2008, 3, 31), false)).toBe(60);
    expect(days360(date(2008, 1, 30), date(2008, 3, 31), false)).toBe(60);
    // A first date of 28 or 29 February moves to 30; a second day 31 then stays (basis 0).
    expect(days360(date(2008, 2, 29), date(2008, 3, 31), false)).toBe(31);
    expect(days360(date(2008, 2, 29), date(2008, 3, 31), true)).toBe(30);
    expect(days360(date(2007, 2, 28), date(2007, 8, 15), false)).toBe(165);
    expect(days360(date(2008, 1, 15), date(2008, 2, 29), false)).toBe(45);
    expect(days360(date(2007, 1, 25), date(2007, 11, 15), false)).toBe(290);
  });

  test('the days of the year by a basis', () => {
    const d = SYSTEM_1900;
    const a = d.serial(date(2007, 3, 1));
    expect(yearDays(a, d.serial(date(2008, 2, 28)), 1, d, counter())).toBe(365);
    expect(yearDays(a, d.serial(date(2008, 2, 29)), 1, d, counter())).toBe(366);
    const y1900 = d.serial(date(1900, 1, 1));
    expect(yearDays(y1900, d.serial(date(1900, 12, 31)), 1, d, counter())).toBe(365);
    expect(yearDays(a, a + 10, 0, d, counter())).toBe(360);
    expect(yearDays(a, a + 10, 2, d, counter())).toBe(360);
    expect(yearDays(a, a + 10, 3, d, counter())).toBe(365);
    expect(yearDays(a, a + 10, 4, d, counter())).toBe(360);
  });

  test('the normal length of a quasi-coupon period', () => {
    const d = SYSTEM_1900;
    const from = d.serial(date(2006, 6, 15));
    expect(normalLength(from, from + 183, 1, 2, d, counter())).toBe(182.5);
    expect(normalLength(from, from + 183, 0, 2, d, counter())).toBe(180);
    expect(normalLength(from, from + 183, 3, 4, d, counter())).toBe(91.25);
    // A period that holds 2008-02-29 has no measured normal length.
    const leap = d.serial(date(2007, 12, 15));
    expect(normalLength(leap, leap + 183, 1, 2, d, counter())).toBeNull();
  });

  test('coupon dates follow the last day of the month of maturity', () => {
    const d = SYSTEM_1900;
    const c = coupons(d.serial(date(2008, 3, 15)), d.serial(date(2009, 8, 31)), 2, d);
    expect(d.civil(c.previous)).toEqual(date(2008, 2, 29));
    expect(d.civil(c.next)).toEqual(date(2008, 8, 31));
    expect(c.count).toBe(3);
    const q = quasiDates(d.serial(date(2009, 8, 31)), 4, d);
    expect(d.civil(q.at(-1))).toEqual(date(2009, 5, 31));
    expect(q.indexAt(d.serial(date(2009, 5, 30)))).toBe(-2);
    expect(q.indexAt(d.serial(date(2009, 5, 31)))).toBe(-1);
  });

  test('the leap day test charges one step for each year that it reads', () => {
    const d = SYSTEM_1900;
    const run = counter();
    yearDays(d.serial(date(2001, 3, 1)), d.serial(date(2003, 2, 1)), 1, d, run);
    expect(run.steps).toBe(3);
  });
});
