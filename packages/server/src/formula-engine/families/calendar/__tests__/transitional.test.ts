/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The calendar of a connected workbook: ECMA-376 Part 4, 15.3.4. The other files of this folder
// use the strict calendar for most cases. From 1900-03-01 both calendars number a day in the
// same way, so each value here must be equal in both.
import { describe, expect, test } from 'bun:test';
import { STRICT_1900, TRANSITIONAL_1900, at } from './harness';

const strict = at(STRICT_1900);
const connected = at(TRANSITIONAL_1900);

const SHARED: readonly (readonly [string, string])[] = [
  ['DATE(2006,1,1)', '38718'],
  ['DATE(2008,14,2)', '39846'],
  ['DATE(9999,12,31)', '2958465'],
  ['DATEVALUE("2004-02-29")', '38046'],
  ['DAY(38719.99)', '2'],
  ['MONTH(38719.99)', '1'],
  ['YEAR(38719.99)', '2006'],
  ['DAY(61)&"-"&MONTH(61)&"-"&YEAR(61)', '"1-3-1900"'],
  ['EDATE(DATE(2006,1,31),1)', '38776'],
  ['EOMONTH(DATE(2004,1,15),1)', '38046'],
  ['DATEDIF("2001-06-01","2002-08-15","D")', '440'],
  ['DATEDIF("2001-06-01","2002-08-15","YD")', '75'],
  ['DATEDIF("2001-01-31","2001-03-01","MD")', 'function-not-calculated DATEDIF'],
  ['DAYS360(DATE(2006,1,30),DATE(2006,2,1))', '1'],
  ['YEARFRAC(DATE(2004,3,1),DATE(2006,3,1),1)', String(730 / (1096 / 3))],
  ['YEARFRAC(DATE(2004,3,1),DATE(2004,6,1),1)', 'function-not-calculated YEARFRAC'],
  ['WEEKDAY(DATE(2006,1,2))', '2'],
  ['WEEKNUM(DATE(2006,1,2))', '1'],
  ['WEEKNUM(DATE(2006,1,2),21)', '1'],
  ['WEEKNUM(DATE(2006,1,1),21)', 'function-not-calculated WEEKNUM'],
  ['NETWORKDAYS(DATE(2006,1,1),DATE(2006,1,31),E1:E2)', '20'],
  ['NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,1,31),1,E1:E2)', '20'],
  ['WORKDAY(DATE(2006,1,1),10,E1:E2)', '38734'],
  ['WORKDAY.INTL(DATE(2006,1,1),10,1,E1:E2)', '38734'],
  ['HOUR(38719.75)', '18'],
  ['MINUTE(38719.75)', '0'],
  ['SECOND(38719.75)', '0'],
  ['TIME(27,0,0)', '0.125'],
  ['TIMEVALUE("2006-01-02T06:00")', '0.25'],
];

describe('the calendar of a connected workbook', () => {
  test.each(SHARED)('%s is equal in the strict and transitional calendars', (formula, value) => {
    expect(connected(formula)).toBe(value);
    expect(strict(formula)).toBe(value);
  });

  // Part 4, 15.3.4: the lower limit is 1. The family refuses the days before 1900-03-01 whose
  // number differs between the calendars.
  test('the first and the last serial', () => {
    expect(connected('YEAR(1)&"-"&MONTH(1)&"-"&DAY(1)')).toBe('"1900-1-1"');
    expect(connected('MONTH(60)')).toBe('function-not-calculated MONTH');
    expect(connected('YEAR(2958465.9)')).toBe('9999');
    expect(connected('YEAR(2958466)')).toBe('#NUM!');
  });

  // An empty cell is serial 0, below that limit. The strict calendar has a day for it.
  test('an empty cell is out of range for each date function', () => {
    for (const name of ['DAY', 'MONTH', 'YEAR', 'WEEKDAY']) {
      expect(connected(`${name}(Z1)`)).toBe('#NUM!');
      expect(strict(`${name}(Z1)`)).not.toBe('#NUM!');
    }
  });
});
