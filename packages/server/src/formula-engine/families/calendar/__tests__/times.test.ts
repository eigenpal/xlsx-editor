/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// TIME (ECMA-376 Part 1, 18.17.7.323), TIMEVALUE (18.17.7.324), HOUR (18.17.7.144), MINUTE
// (18.17.7.214) and SECOND (18.17.7.287): the time of day of 18.17.4.2, at the millisecond.
import { describe, expect, test } from 'bun:test';
import { STRICT_1900, STRICT_1904, TRANSITIONAL_1900, at } from './harness';

const s1900 = at(STRICT_1900);
const t1900 = at(TRANSITIONAL_1900);
const s1904 = at(STRICT_1904);

describe('TIME (18.17.7.323)', () => {
  test('hours, minutes and seconds give a fraction of a day', () => {
    expect(s1900('TIME(12,0,0)')).toBe('0.5');
    expect(s1900('TIME(18,0,0)')).toBe('0.75');
    expect(s1900('TIME(0,0,1)*86400')).toBe('1');
    // 750 minutes is 45,000 seconds; 27 hours wrap to 3 hours.
    expect(s1900('TIME(0,750,0)')).toBe(String(45000 / 86400));
    expect(s1900('TIME(27,0,0)')).toBe('0.125');
    expect(s1900('TIME(24,0,0)')).toBe('0');
    expect(s1904('TIME(6,0,0)')).toBe('0.25');
  });

  test('each argument truncates, then must be from 0 to 32767', () => {
    // 32767 hours is 117,961,200 seconds: 25,200 seconds past a whole day.
    expect(s1900('TIME(32767,0,0)')).toBe(String(25200 / 86400));
    expect(s1900('TIME(0,0,32767)')).toBe(String(32767 / 86400));
    expect(s1900('TIME(12.9,0.9,0.9)')).toBe('0.5');
    expect(s1900('TIME(-0.5,0,0)')).toBe('0');
    expect(s1900('TIME(32768,0,0)')).toBe('#NUM!');
    expect(s1900('TIME(0,32768,0)')).toBe('#NUM!');
    expect(s1900('TIME(-1,0,0)')).toBe('#NUM!');
    expect(s1900('TIME(0,-1,0)')).toBe('#NUM!');
    expect(s1900('TIME(0,0,-1)')).toBe('#NUM!');
  });

  test('coercions and errors', () => {
    expect(s1900('TIME("12",Z1,Z1)')).toBe('0.5');
    expect(s1900('TIME(Z2,0,0)')).toBe(String(1 / 24));
    expect(s1900('TIME(Z4,0,0)')).toBe('#VALUE!');
    expect(s1900('TIME(Z4,Z5,0)')).toBe('#N/A');
    expect(s1900('TIME(12,0)')).toBe('function-not-calculated TIME');
    expect(s1900('TIME(12,,0)')).toBe('function-not-calculated TIME');
  });
});

describe('TIMEVALUE (18.17.7.324)', () => {
  test('a time text gives its fraction of a day', () => {
    expect(s1900('TIMEVALUE("12:00")')).toBe('0.5');
    expect(s1900('TIMEVALUE("18:00:00")')).toBe('0.75');
    expect(s1900('TIMEVALUE("2006-01-02T06:00")')).toBe('0.25');
    expect(s1900('TIMEVALUE("00:00:01.5")*86400')).toBe('1.5');
    // A date alone has the time 0.
    expect(s1900('TIMEVALUE("2006-01-02")')).toBe('0');
    expect(t1900('TIMEVALUE("06:00")')).toBe('0.25');
  });

  test('a time just below midnight stays in its day', () => {
    // 23:59:59.9999 rounds to 24:00 at the millisecond: it is kept at 23:59:59.999.
    expect(s1900('TIMEVALUE("23:59:59.9999")<1')).toBe('TRUE');
    expect(s1900('HOUR(TIMEVALUE("23:59:59.9999"))')).toBe('23');
    expect(s1900('SECOND("23:59:59.9999")')).toBe('59');
  });

  test('a value that names no time', () => {
    expect(s1900('TIMEVALUE("24:00")')).toBe('#VALUE!');
    expect(s1900('TIMEVALUE("12:60")')).toBe('#VALUE!');
    expect(s1900('TIMEVALUE("12:00:60")')).toBe('#VALUE!');
    expect(s1900('TIMEVALUE(0.5)')).toBe('#VALUE!');
    expect(s1900('TIMEVALUE(Z1)')).toBe('#VALUE!');
    expect(s1900('TIMEVALUE("")')).toBe('#VALUE!');
    expect(s1900('TIMEVALUE("1200")')).toBe('#VALUE!');
    expect(s1900('TIMEVALUE(Z5)')).toBe('#N/A');
    expect(s1900('TIMEVALUE("6 PM")')).toBe('text-conversion');
    expect(s1900('TIMEVALUE("12:00 ")')).toBe('0.5');
    expect(s1900('TIMEVALUE("12:00:00.")')).toBe('text-conversion');
  });
});

describe('HOUR, MINUTE and SECOND (18.17.7.144, 18.17.7.214, 18.17.7.287)', () => {
  test('the parts of the time of day', () => {
    // The examples of the subclauses.
    expect(s1900('HOUR(DATE(2006,2,26)+TIME(2,10,20))')).toBe('2');
    expect(s1900('MINUTE(DATE(2006,2,26)+TIME(2,10,20))')).toBe('10');
    expect(s1900('SECOND(DATE(2006,2,26)+TIME(2,10,20))')).toBe('20');
    expect(s1900('HOUR(TIME(22,56,34))&MINUTE(TIME(22,56,34))&SECOND(TIME(22,56,34))')).toBe(
      '"225634"'
    );
    expect(s1900('HOUR(0)&MINUTE(0)&SECOND(0)')).toBe('"000"');
    expect(s1900('HOUR(10.5)&"-"&MINUTE(10.5)&"-"&SECOND(10.5)')).toBe('"12-0-0"');
    expect(s1900('HOUR("22:53:12")&"-"&MINUTE("22:53:12")&"-"&SECOND("22:53:12")')).toBe(
      '"22-53-12"'
    );
    // 18.17.4.2: the time of -4.25 is 18:00.
    expect(s1900('HOUR(-4.25)')).toBe('18');
  });

  test('the parts read the time at the millisecond', () => {
    // 0.999999 of a day is 86,399.9136 seconds: 86,399.914 at the millisecond.
    expect(s1900('HOUR(1.999999)&"-"&MINUTE(1.999999)&"-"&SECOND(1.999999)')).toBe('"23-59-59"');
    // 0.99999999999 of a day rounds to midnight at the millisecond and stays in its day.
    expect(s1900('SECOND(0.99999999999)')).toBe('59');
    expect(s1900('SECOND(TIME(0,0,1)-0.0000001/86400)')).toBe('1');
    // 12:00:00.9997 is 12:00:01 at the millisecond, and 12:00:00.6 is in second 0.
    expect(s1900('SECOND(0.5+0.9997/86400)')).toBe('1');
    expect(s1900('SECOND(0.5+0.6/86400)')).toBe('0');
  });

  test('the range of the date systems', () => {
    expect(s1900('HOUR(2958465.75)')).toBe('18');
    expect(s1900('HOUR(2958466)')).toBe('#NUM!');
    expect(s1900('HOUR(-693593.5)')).toBe('#NUM!');
    expect(s1900('HOUR(-693592.5)')).toBe('12');
    expect(s1904('MINUTE(-695055.5)')).toBe('#NUM!');
    expect(s1904('MINUTE(2957003.5)')).toBe('0');
    // Part 4: day 0 is the base date, and serials 2 to 60 still have a time of day.
    expect(t1900('HOUR(0.5)')).toBe('12');
    expect(t1900('HOUR(30.25)')).toBe('6');
    expect(t1900('HOUR(-0.5)')).toBe('#NUM!');
  });

  test('coercions and errors', () => {
    expect(s1900('HOUR("2006-01-02T06:30:15")&MINUTE("06:30")&SECOND("06:30:15")')).toBe('"63015"');
    expect(s1900('HOUR(Z1)')).toBe('0');
    expect(s1900('HOUR(Z2)')).toBe('0');
    expect(s1900('HOUR(Z4)')).toBe('#VALUE!');
    expect(s1900('HOUR(Z5)')).toBe('#N/A');
    expect(s1900('HOUR("10:53:12 pm")')).toBe('text-conversion');
    expect(s1900('HOUR()')).toBe('function-not-calculated HOUR');
  });
});
