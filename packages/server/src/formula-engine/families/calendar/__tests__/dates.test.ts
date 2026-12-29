/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// DATE (ECMA-376 Part 1, 18.17.7.74), DATEVALUE (18.17.7.76), DAY (18.17.7.78), MONTH
// (18.17.7.220), YEAR (18.17.7.351), EDATE (18.17.7.105) and EOMONTH (18.17.7.107), over the date
// systems of 18.17.4.1 and the 1900 date system of Part 4, 15.3.4. Each expected serial is the
// count of days from the base date of its date system.
import { describe, expect, test } from 'bun:test';
import { STRICT_1900, STRICT_1904, TRANSITIONAL_1900, at, calc } from './harness';

const s1900 = at(STRICT_1900);
const t1900 = at(TRANSITIONAL_1900);
const s1904 = at(STRICT_1904);

describe('DATE (18.17.7.74)', () => {
  test('a year, a month and a day give the serial date', () => {
    // 2006-01-01 is 38718 days after 1899-12-30, and 37256 days after 1904-01-01.
    expect(s1900('DATE(2006,1,1)')).toBe('38718');
    expect(s1904('DATE(2006,1,1)')).toBe('37256');
    expect(t1900('DATE(2006,1,1)')).toBe('38718');
    // The examples of the subclause: a month past 12 and a day below 1 move the date.
    expect(s1900('DATE(2008,14,2)')).toBe('39846');
    expect(s1900('DATE(2008,1,-15)')).toBe('39432');
    expect(s1900('DATE(2006,0,0)')).toBe('38686');
  });

  test('the year below 100 or 1900 by date system', () => {
    // 1900 date system: 0–99 add 1900. 1904 date system: 0–1899 add 1900.
    expect(s1900('DATE(0,1,1)')).toBe('2');
    expect(s1900('DATE(99,12,31)')).toBe(s1900('DATE(1999,12,31)'));
    expect(s1904('DATE(4,1,1)')).toBe('0');
    expect(s1904('DATE(1899,1,1)')).toBe('692136');
    // 1900 date system: from 100 the year is itself, proleptic in the strict class.
    expect(s1900('DATE(100,1,1)')).toBe('-657434');
    expect(s1900('DATE(1899,12,31)')).toBe('1');
  });

  test('the limits of the date systems', () => {
    expect(s1900('DATE(9999,12,31)')).toBe('2958465');
    expect(s1904('DATE(9999,12,31)')).toBe('2957003');
    expect(s1900('DATE(9999,12,32)')).toBe('#NUM!');
    expect(s1900('DATE(10000,1,1)')).toBe('#NUM!');
    expect(s1900('DATE(-1,1,1)')).toBe('#NUM!');
    expect(s1900('DATE(100,1,0)')).toBe('-657435');
    // A month or a day count too large to add exactly is not calculated.
    expect(s1900('DATE(2006,1,2^41)')).toBe('function-not-calculated DATE');
    expect(s1900('DATE(2006,1,2^39)')).toBe('#NUM!');
  });

  test('the 1900 date systems from 1900-01-01 to 1900-03-01', () => {
    // Strict: 1900-01-01 is 2 and 1900-03-01 is 61, with no 1900-02-29.
    expect(s1900('DATE(1900,1,1)')).toBe('2');
    expect(s1900('DATE(1900,2,28)')).toBe('60');
    expect(s1900('DATE(1900,2,29)')).toBe('61');
    expect(s1900('DATE(1900,3,1)')).toBe('61');
    // Transitional: 1900-01-01 is 1 and 1900-03-01 is 61; the dates between have no stated serial.
    expect(t1900('DATE(1900,1,1)')).toBe('1');
    expect(t1900('DATE(0,1,1)')).toBe('1');
    expect(t1900('DATE(1900,3,1)')).toBe('61');
    expect(t1900('DATE(1900,1,2)')).toBe('function-not-calculated DATE');
    expect(t1900('DATE(1900,2,28)')).toBe('function-not-calculated DATE');
    expect(t1900('DATE(1899,12,31)')).toBe('function-not-calculated DATE');
    expect(t1900('DATE(1900,1,0)')).toBe('#NUM!');
  });

  test('arguments convert in a number context and truncate', () => {
    expect(s1900('DATE(2006.9,1.9,1.9)')).toBe('38718');
    expect(s1900('DATE("2006","1","1")')).toBe('38718');
    expect(s1900('DATE(2006,Z2,Z2)')).toBe('38718');
    expect(s1900('DATE(2006,1,Z1)')).toBe('38717');
    expect(s1900('DATE(Z4,1,1)')).toBe('#VALUE!');
    expect(s1900('DATE("2006-1",1,1)')).toBe('text-conversion');
    expect(s1900('DATE(2006,Z4,Z5)')).toBe('#N/A');
    expect(s1900('DATE(1/0,Z5,1)')).toBe('#DIV/0!');
    expect(s1900('DATE(2006,1)')).toBe('function-not-calculated DATE');
    expect(s1900('DATE(2006,1,)')).toBe('function-not-calculated DATE');
    expect(calc('DATE(2006,1,G1)').value).toStartWith('input-not-calculated');
  });
});

describe('DAY, MONTH and YEAR (18.17.7.78, 18.17.7.220, 18.17.7.351)', () => {
  test('the parts of the date of a serial date-time', () => {
    expect(s1900('DAY(38719.99)')).toBe('2');
    expect(s1900('MONTH(38719.99)')).toBe('1');
    expect(s1900('YEAR(38719.99)')).toBe('2006');
    expect(s1904('YEAR(37256)')).toBe('2006');
    // 18.17.4.1: serial 0 is 1899-12-30 and 1904-01-01; a negative serial is a date before it.
    expect(s1900('DAY(0)&"-"&MONTH(0)&"-"&YEAR(0)')).toBe('"30-12-1899"');
    expect(s1904('DAY(0)&"-"&MONTH(0)&"-"&YEAR(0)')).toBe('"1-1-1904"');
    expect(s1900('DAY(-1)')).toBe('29');
    // 18.17.4.2: the date of -4.25 is the day of -5.
    expect(s1900('DAY(-4.25)')).toBe('25');
  });

  test('the range of the date systems', () => {
    expect(s1900('YEAR(-693593)&"-"&DAY(-693593)')).toBe('"1-1"');
    expect(s1900('DAY(-693594)')).toBe('#NUM!');
    expect(s1900('YEAR(2958465.9)')).toBe('9999');
    expect(s1900('YEAR(2958466)')).toBe('#NUM!');
    expect(s1904('DAY(-695055)')).toBe('1');
    expect(s1904('DAY(-695056)')).toBe('#NUM!');
    expect(s1904('YEAR(2957003)')).toBe('9999');
    expect(s1904('YEAR(2957004)')).toBe('#NUM!');
  });

  test('the 1900 date systems near 1900-02-29', () => {
    expect(s1900('DAY(60)&"-"&MONTH(60)')).toBe('"28-2"');
    expect(s1900('DAY(61)&"-"&MONTH(61)')).toBe('"1-3"');
    expect(t1900('DAY(1)&"-"&MONTH(1)&"-"&YEAR(1)')).toBe('"1-1-1900"');
    expect(t1900('DAY(61)&"-"&MONTH(61)')).toBe('"1-3"');
    for (const serial of [2, 59, 60, 60.5])
      expect(t1900(`DAY(${serial})`)).toBe('function-not-calculated DAY');
    expect(t1900('YEAR(0)')).toBe('#NUM!');
  });

  test('a date text, a reference and the coercions', () => {
    expect(s1900('DAY("2006-01-02")')).toBe('2');
    expect(s1900('MONTH("2006-03-02T10:00")')).toBe('3');
    expect(s1900('DAY("2006/1/2")')).toBe('text-conversion');
    expect(s1900('DAY("2006-02-30")')).toBe('#VALUE!');
    // Z3 holds the text "2": serial 2 is 1900-01-01 in the strict class.
    expect(s1900('DAY(Z3)')).toBe('1');
    expect(s1900('DAY(Z1)')).toBe('30');
    expect(s1900('DAY(Z4)')).toBe('#VALUE!');
    expect(s1900('DAY(Z5)')).toBe('#N/A');
    // A range gives its implicit intersection with row 2: E2 is 2006-01-16.
    expect(s1900('DAY(E1:E2)')).toBe('16');
    expect(s1900('DAY({38719,38733})')).toBe('2');
    expect(s1900('DAY()')).toBe('function-not-calculated DAY');
    expect(s1900('DAY(1,2)')).toBe('function-not-calculated DAY');
  });
});

describe('DATEVALUE (18.17.7.76)', () => {
  test('a date text gives the serial date of its date', () => {
    expect(s1900('DATEVALUE("2006-01-02")')).toBe('38719');
    expect(s1904('DATEVALUE("2006-01-02")')).toBe('37257');
    expect(s1900('DATEVALUE("2006-01-02T23:59:59")')).toBe('38719');
    expect(s1900('DATEVALUE(" 2006-01-02 ")')).toBe('38719');
    // A time alone has the date 0.
    expect(s1900('DATEVALUE("12:00")')).toBe('0');
    expect(s1900('DATEVALUE("1900-01-01")')).toBe('2');
    expect(t1900('DATEVALUE("1900-01-01")')).toBe('1');
    expect(t1900('DATEVALUE("1900-02-01")')).toBe('function-not-calculated DATEVALUE');
    expect(s1900('DATEVALUE("0001-01-01")')).toBe('-693593');
  });

  test('a value that names no date', () => {
    expect(s1900('DATEVALUE(38719)')).toBe('#VALUE!');
    expect(s1900('DATEVALUE(TRUE)')).toBe('#VALUE!');
    expect(s1900('DATEVALUE(Z1)')).toBe('#VALUE!');
    expect(s1900('DATEVALUE("")')).toBe('#VALUE!');
    expect(s1900('DATEVALUE("abc")')).toBe('#VALUE!');
    expect(s1900('DATEVALUE("123")')).toBe('#VALUE!');
    expect(s1900('DATEVALUE("2006-13-01")')).toBe('#VALUE!');
    expect(s1900('DATEVALUE("2006-02-29")')).toBe('#VALUE!');
    expect(s1900('DATEVALUE("2004-02-29")')).toBe('38046');
    expect(s1900('DATEVALUE("2006-01-02T24:00")')).toBe('#VALUE!');
    expect(s1900('DATEVALUE(Z5)')).toBe('#N/A');
    // A text in the form of a locale is not read with no reader of that locale.
    expect(s1900('DATEVALUE("1/2/2006")')).toBe('text-conversion');
    expect(s1900('DATEVALUE("2 Jan 2006")')).toBe('text-conversion');
  });
});

describe('EDATE and EOMONTH (18.17.7.105, 18.17.7.107)', () => {
  test('a date some months away', () => {
    // 2006-01-31 is 38748; a shorter month gives its last day.
    expect(s1900('EDATE(DATE(2006,1,31),1)')).toBe('38776');
    expect(s1900('EDATE(DATE(2006,1,31),5)')).toBe('38898');
    expect(s1900('EDATE(DATE(2006,1,31),-1)')).toBe('38717');
    expect(s1900('EDATE(DATE(2004,3,31),-1)')).toBe('38046');
    expect(s1900('EDATE(38718.9,1.9)')).toBe('38749');
    expect(s1900('EDATE(38718,-1.9)')).toBe('38687');
    expect(s1904('EDATE(37256,12)')).toBe('37621');
  });

  test('the last day of a month some months away', () => {
    expect(s1900('EOMONTH(DATE(2006,1,1),0)')).toBe('38748');
    expect(s1900('EOMONTH(DATE(2006,1,15),1)')).toBe('38776');
    expect(s1900('EOMONTH(DATE(2006,1,1),-1)')).toBe('38717');
    expect(s1900('EOMONTH(DATE(2004,1,15),1)')).toBe('38046');
    expect(s1900('EOMONTH(DATE(2006,1,1),23)')).toBe(s1900('DATE(2007,12,31)'));
  });

  test('the range, the 1900 date systems and the coercions', () => {
    expect(s1900('EDATE(2958465,1)')).toBe('#NUM!');
    expect(s1900('EOMONTH(-693593,-1)')).toBe('#NUM!');
    expect(s1900('EDATE(-693594,1)')).toBe('#NUM!');
    expect(s1900('EDATE(1,200000)')).toBe('#NUM!');
    expect(s1900('EDATE(1,1e300)')).toBe('#NUM!');
    expect(s1900('EOMONTH(2958465,0)')).toBe('2958465');
    // Strict: 1900-02-01 is 31 days after 1900-01-01, which is 2.
    expect(s1900('EDATE(61,-1)')).toBe('33');
    expect(t1900('EDATE(61,-1)')).toBe('function-not-calculated EDATE');
    expect(t1900('EOMONTH(1,1)')).toBe('function-not-calculated EOMONTH');
    expect(t1900('EOMONTH(1,2)')).toBe('91');
    expect(t1900('EDATE(1,0)')).toBe('1');
    expect(s1900('EDATE("2006-01-31",Z2)')).toBe('38776');
    expect(s1900('EDATE(Z4,1)')).toBe('#VALUE!');
    expect(s1900('EDATE(1,Z4)')).toBe('#VALUE!');
    expect(s1900('EDATE(Z4,Z5)')).toBe('#N/A');
    expect(s1900('EDATE(1,)')).toBe('function-not-calculated EDATE');
  });
});
