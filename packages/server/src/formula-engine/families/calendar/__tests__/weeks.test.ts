/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// WEEKDAY (ECMA-376 Part 1, 18.17.7.344) and WEEKNUM (18.17.7.345). 2006-01-01 (38718) is a
// Sunday; 1899-12-30 (serial 0 of the 1900 date system) is a Saturday; 1904-01-01 is a Friday.
import { describe, expect, test } from 'bun:test';
import { STRICT_1900, STRICT_1904, TRANSITIONAL_1900, at } from './harness';

const s1900 = at(STRICT_1900);
const t1900 = at(TRANSITIONAL_1900);
const s1904 = at(STRICT_1904);

describe('WEEKDAY (18.17.7.344)', () => {
  test('each flag numbers the weekday from its first day', () => {
    expect(s1900('WEEKDAY(38718)')).toBe('1');
    expect(s1900('WEEKDAY(38718,1)')).toBe('1');
    expect(s1900('WEEKDAY(38718,2)')).toBe('7');
    expect(s1900('WEEKDAY(38718,3)')).toBe('6');
    const flags = [11, 12, 13, 14, 15, 16, 17].map((f) => s1900(`WEEKDAY(38718,${f})`));
    expect(flags).toEqual(['7', '6', '5', '4', '3', '2', '1']);
    // 2006-02-14 is a Tuesday.
    expect(s1900('WEEKDAY(DATE(2006,2,14))')).toBe('3');
    expect(s1900('WEEKDAY(DATE(2006,2,14),2)')).toBe('2');
    expect(s1900('WEEKDAY(DATE(2006,2,14),3)')).toBe('1');
    expect(s1904('WEEKDAY(0)')).toBe('6');
  });

  test('the serial value and the flag truncate toward zero', () => {
    expect(s1900('WEEKDAY(38718.9)')).toBe('1');
    // -0.5 truncates to day 0, a Saturday; its floor would be a Friday.
    expect(s1900('WEEKDAY(-0.5)')).toBe('7');
    expect(s1900('WEEKDAY(-1)')).toBe('6');
    expect(s1900('WEEKDAY(38718,2.9)')).toBe('7');
    expect(s1900('WEEKDAY(38718,"2")')).toBe('7');
    expect(s1900('WEEKDAY(38718,Z2)')).toBe('1');
  });

  test('a flag outside the table, the range and the errors', () => {
    for (const flag of [0, 4, 10, 18, 21, -1])
      expect(s1900(`WEEKDAY(38718,${flag})`)).toBe('#NUM!');
    expect(s1900('WEEKDAY(38718,Z1)')).toBe('#NUM!');
    expect(s1900('WEEKDAY(2958466)')).toBe('#NUM!');
    expect(s1900('WEEKDAY(-693593)')).toBe('2');
    expect(s1900('WEEKDAY(-693594)')).toBe('#NUM!');
    expect(s1900('WEEKDAY(Z4)')).toBe('#VALUE!');
    expect(s1900('WEEKDAY(38718,Z4)')).toBe('#VALUE!');
    expect(s1900('WEEKDAY(Z4,Z5)')).toBe('#N/A');
    expect(s1900('WEEKDAY("2006-01-01")')).toBe('1');
    expect(s1900('WEEKDAY(38718,)')).toBe('function-not-calculated WEEKDAY');
    expect(s1900('WEEKDAY(38718,1,1)')).toBe('function-not-calculated WEEKDAY');
  });

  test('the 1900 date systems before 1900-03-01', () => {
    expect(s1900('WEEKDAY(1)')).toBe('1');
    expect(s1900('WEEKDAY(60)')).toBe('4');
    expect(s1900('WEEKDAY(61)')).toBe('5');
    expect(t1900('WEEKDAY(61)')).toBe('5');
    // Part 4 states no weekday before 1900-03-01.
    expect(t1900('WEEKDAY(1)')).toBe('function-not-calculated WEEKDAY');
    expect(t1900('WEEKDAY(60.5)')).toBe('function-not-calculated WEEKDAY');
    expect(t1900('WEEKDAY(0)')).toBe('#NUM!');
  });
});

describe('WEEKNUM (18.17.7.345)', () => {
  test('System 1: the week of January 1 is week 1', () => {
    expect(s1900('WEEKNUM(38718)')).toBe('1');
    expect(s1900('WEEKNUM(DATE(2006,1,7))')).toBe('1');
    expect(s1900('WEEKNUM(DATE(2006,1,8))')).toBe('2');
    expect(s1900('WEEKNUM(DATE(2006,1,2),2)')).toBe('2');
    expect(s1900('WEEKNUM(DATE(2006,1,2),11)')).toBe('2');
    expect(s1900('WEEKNUM(DATE(2006,1,2),12)')).toBe('1');
    expect(s1900('WEEKNUM(DATE(2006,1,3),12)')).toBe('2');
    expect(s1900('WEEKNUM(DATE(2006,1,7),17)')).toBe('1');
    // 2006-02-25 is a Saturday, day 56 of its year.
    expect(s1900('WEEKNUM(38773)')).toBe('8');
    expect(s1900('WEEKNUM(38773,2)')).toBe('9');
    expect(s1900('WEEKNUM(DATE(2006,12,31))')).toBe('53');
    expect(s1904('WEEKNUM(37256)')).toBe('1');
  });

  test('System 2: the week of ISO 8601', () => {
    expect(s1900('WEEKNUM(DATE(2006,1,2),21)')).toBe('1');
    expect(s1900('WEEKNUM(38352,21)')).toBe('53');
    expect(s1900('WEEKNUM(38773,21)')).toBe('8');
    // The week of another year: the text and the example disagree, and ISOWEEKNUM refuses it.
    // 2006-01-01 is in week 52 of 2005, 2008-12-30 in week 1 of 2009, 2021-01-03 in week 53.
    for (const date of ['DATE(2006,1,1)', '39812', 'DATE(2021,1,3)'])
      expect(s1900(`WEEKNUM(${date},21)`)).toBe('function-not-calculated WEEKNUM');
  });

  test('other flags and errors', () => {
    expect(s1900('WEEKNUM(38773,)')).toBe('function-not-calculated WEEKNUM');
    expect(s1900('WEEKNUM(38773.9,2.9)')).toBe('9');
    expect(s1900('WEEKNUM(-0.5)')).toBe('52');
    for (const flag of [0, 3, 10, 18, 20, 22])
      expect(s1900(`WEEKNUM(38718,${flag})`)).toBe('#NUM!');
    expect(s1900('WEEKNUM(2958466)')).toBe('#NUM!');
    expect(s1900('WEEKNUM(Z4)')).toBe('#VALUE!');
    expect(s1900('WEEKNUM(Z5,Z4)')).toBe('#N/A');
    expect(s1900('WEEKNUM(,1)')).toBe('function-not-calculated WEEKNUM');
  });

  test('the 1900 date systems in 1900', () => {
    expect(s1900('WEEKNUM(1)')).toBe('53');
    expect(s1900('WEEKNUM(2)')).toBe('1');
    expect(s1900('WEEKNUM(61)')).toBe('9');
    expect(t1900('WEEKNUM(61)')).toBe('function-not-calculated WEEKNUM');
    expect(t1900('WEEKNUM(DATE(1901,1,1))')).toBe('1');
    expect(t1900('WEEKNUM(1)')).toBe('function-not-calculated WEEKNUM');
  });
});
