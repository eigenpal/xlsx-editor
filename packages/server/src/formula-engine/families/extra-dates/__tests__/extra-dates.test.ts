/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// DAY counts and ISO weeks in both calendars. ECMA-376 Part 1,
// 18.17.4.1 and Part 4, 15.3.4.
import { describe, expect, test } from 'bun:test';
import { entries as calendarEntries } from '../../calendar';
import { entries, profileOf, SIGNATURES, type ExtraDatesProfile } from '../index';
import { ALL, STRICT_1900, STRICT_1904, TRANSITIONAL_1900, evaluate, value } from './extra-eval';

const in1900 = { profile: ALL, calendar: STRICT_1900 };
const in1904 = { profile: ALL, calendar: STRICT_1904 };
const inPart4 = { profile: ALL, calendar: TRANSITIONAL_1900 };
const NOT = (name: string) => `function-not-calculated ${name}`;
/** The value of `text` and the gaps that it reported. */
const open = (text: string, options = in1900) => {
  const r = evaluate(text, options);
  return [r.value, r.gaps.map(([, gap]) => gap)];
};

describe('the profile', () => {
  test('without a profile, or with another signature text, no entry calculates', () => {
    const wrong: ExtraDatesProfile = {
      accepted: new Map([['DAYS', 'DAYS(start-date, end-date)']]),
    };
    for (const options of [{ calendar: STRICT_1900 }, { profile: wrong, calendar: STRICT_1900 }]) {
      // The refusal comes before any argument: the #N/A of Z5 is never read.
      expect(value('DAYS(Z5,1)', options)).toBe(NOT('DAYS'));
      expect(value('ISOWEEKNUM(Z5)', options)).toBe(NOT('ISOWEEKNUM'));
    }
    // A refused call evaluates no argument: its work does not depend on them.
    const steps = (text: string) => evaluate(text, { calendar: STRICT_1900 }).steps;
    expect(steps('DAYS(1+1+1+1+1,1)')).toBe(steps('DAYS(1,1)'));
    // A profile of one function enables that one only.
    const days = profileOf(['DAYS']);
    expect(value('DAYS(38733,38719)', { profile: days, calendar: STRICT_1900 })).toBe('14');
    expect(value('ISOWEEKNUM(38733)', { profile: days, calendar: STRICT_1900 })).toBe(
      NOT('ISOWEEKNUM')
    );
  });

  test('the date functions need the calendar of the workbook', () => {
    expect(value('DAYS(38733,38719)', { profile: ALL })).toBe(NOT('DAYS'));
    expect(value('ISOWEEKNUM(38719)', { profile: ALL })).toBe(NOT('ISOWEEKNUM'));
  });

  test('each signature text is fixed, and the map holds exactly the two names', () => {
    expect(Object.keys(SIGNATURES)).toEqual(['DAYS', 'ISOWEEKNUM']);
    expect([...entries().keys()]).toEqual(['DAYS', 'ISOWEEKNUM']);
    expect(Object.isFrozen(SIGNATURES)).toBe(true);
  });

  test('the saved spelling with the prefix _xlfn. names the same entry', () => {
    expect(value('_xlfn.DAYS(38733,38719)', in1900)).toBe('14');
    expect(value('_xlfn.ISOWEEKNUM(38719)', in1900)).toBe('1');
  });
});

describe('DAYS', () => {
  test('the days from the start to the end, negative when the start is later', () => {
    expect(value('DAYS(38733,38719)', in1900)).toBe('14');
    expect(value('DAYS(38719,38733)', in1900)).toBe('-14');
    expect(value('DAYS(38719,38719)', in1900)).toBe('0');
    // The "D" example of DATEDIF (18.17.7.75): 2001-06-01 to 2002-08-15 is 440 days.
    expect(value('DAYS(37483,37043)', in1900)).toBe('440');
    // References, a date text of 18.17.4, and times of day.
    expect(value('DAYS(E2,E1)', in1900)).toBe('14');
    expect(value('DAYS(T1,"2006-01-02")', in1900)).toBe('14');
    expect(value('DAYS(38733.99,38719.01)', in1900)).toBe('14');
  });

  test('the range of each date system', () => {
    // 0001-01-01 to 9999-12-31 in the 1900 date system of Part 1.
    expect(value('DAYS(2958465,-693593)', in1900)).toBe('3652058');
    expect(value('DAYS(2958466,0)', in1900)).toBe('#NUM!');
    expect(value('DAYS(0,-693594)', in1900)).toBe('#NUM!');
    // The same span in the 1904 date system, and its upper limit.
    expect(value('DAYS(2957003,-695055)', in1904)).toBe('3652058');
    expect(value('DAYS(2957004,0)', in1904)).toBe('#NUM!');
    expect(value('DAYS(38733,38719)', in1904)).toBe('14');
  });

  test('the 1900 date system of Part 4: no count across the days with no stated date', () => {
    expect(value('DAYS(70,61)', inPart4)).toBe('9');
    expect(open('DAYS(70,1)', inPart4)).toEqual([NOT('DAYS'), ['gap']]);
    expect(open('DAYS(30,61)', inPart4)).toEqual([NOT('DAYS'), ['gap']]);
    expect(value('DAYS(61,0)', inPart4)).toBe('#NUM!');
  });

  test('a negative date with a fraction has two readings: open', () => {
    expect(open('DAYS(-1.5,0)')).toEqual([NOT('DAYS'), ['day-rule']]);
    expect(open('DAYS(0,-0.25)')).toEqual([NOT('DAYS'), ['day-rule']]);
    expect(value('DAYS(-2,0)', in1900)).toBe('-2');
  });

  test('errors, coercions and one-value parameters', () => {
    // The leftmost error stops the call before any argument converts.
    expect(value('DAYS(Z5,Z4)', in1900)).toBe('#N/A');
    expect(value('DAYS(1,Z5)', in1900)).toBe('#N/A');
    // An error stops the call before the text "x" on its left converts.
    expect(value('DAYS(Z4,Z5)', in1900)).toBe('#N/A');
    // An empty cell is serial 0; an array gives its first element; a range its intersection.
    expect(value('DAYS(5,Z1)', in1900)).toBe('5');
    expect(value('DAYS({9,5},1)', in1900)).toBe('8');
    expect(value('DAYS(Y1:Y3,0)', in1900)).toBe('2');
    expect(value('DAYS(1)', in1900)).not.toBe('1');
  });
});

describe('ISOWEEKNUM', () => {
  test('the week of ISO 8601 inside a year', () => {
    // 2006-01-02 is the Monday of week 1; 2006-02-25 is in week 8; 2008-07-01 in week 27.
    expect(value('ISOWEEKNUM(38719)', in1900)).toBe('1');
    expect(value('ISOWEEKNUM(38773)', in1900)).toBe('8');
    expect(value('ISOWEEKNUM(39630)', in1900)).toBe('27');
    // 2004-12-31 is in week 53 of 2004, its own year.
    expect(value('ISOWEEKNUM(38352)', in1900)).toBe('53');
    expect(value('ISOWEEKNUM(38719.99)', in1900)).toBe('1');
    expect(value('ISOWEEKNUM(E1)', in1900)).toBe('1');
    expect(value('ISOWEEKNUM(38719-1462)', in1904)).toBe('1');
  });

  test('a week of another year is open, where 18.17.7.345 and its example disagree', () => {
    // 2006-01-01, 2005-01-01 and 2008-12-29.
    for (const serial of [38718, 38353, 39811])
      expect(open(`ISOWEEKNUM(${serial})`)).toEqual([NOT('ISOWEEKNUM'), ['week-year']]);
  });

  test('the days of 1900 in the 1900 date system of Part 4, the range, and the day rule', () => {
    expect(open('ISOWEEKNUM(10)', inPart4)).toEqual([NOT('ISOWEEKNUM'), ['gap']]);
    expect(open('ISOWEEKNUM(100)', inPart4)).toEqual([NOT('ISOWEEKNUM'), ['gap']]);
    // 1901-01-01, a Tuesday, is in week 1 of 1901.
    expect(value('ISOWEEKNUM(367)', inPart4)).toBe('1');
    expect(value('ISOWEEKNUM(2958466)', in1900)).toBe('#NUM!');
    expect(value('ISOWEEKNUM(0)', inPart4)).toBe('#NUM!');
    expect(open('ISOWEEKNUM(-0.5)')).toEqual([NOT('ISOWEEKNUM'), ['day-rule']]);
    expect(value('ISOWEEKNUM(Z5)', in1900)).toBe('#N/A');
  });
});

describe('work and composition', () => {
  test('each call does a fixed amount of work, whatever its values', () => {
    const steps = (text: string) => evaluate(text, in1900).steps;
    expect(steps('DAYS(2958465,693593)')).toBe(steps('DAYS(2,1)'));
    expect(steps('ISOWEEKNUM(2958465)')).toBe(steps('ISOWEEKNUM(2)'));
  });

  test('a run step cap stops the call', () => {
    expect(value('DAYS(T1,E1)', { ...in1900, limits: { maxRunSteps: 2 } })).toBe('limit');
  });

  test('the entries compose with the calendar family', () => {
    const more = calendarEntries({ calendar: STRICT_1900 });
    expect(value('DAYS(DATE(2002,8,15),DATE(2001,6,1))', { ...in1900, more })).toBe('440');
    expect(value('ISOWEEKNUM(DATE(2006,1,2))', { ...in1900, more })).toBe(
      value('WEEKNUM(DATE(2006,1,2),21)', { ...in1900, more })
    );
  });
});
