/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The extra dates family through the evaluator: the profile gate, DAYS and ISOWEEKNUM in each date
// system of ECMA-376 Part 1, 18.17.4.1 and Part 4, 15.3.4, PDURATION and RRI against the annuity
// relation of 18.17.7.263 and the cash flow family, the open modes, the error order, the
// coercions, the one-value parameters, and the work of a call. Each date is a serial day of the
// 1900 date system unless a test says otherwise: 38719 is 2006-01-02, 38733 is 2006-01-16.
//
// Numbers: an integer result is compared exactly. A logarithm or a power is compared with a
// relative error of at most 1e-14 to the value of plain double arithmetic in the test.
import { describe, expect, test } from 'bun:test';
import { entries as calendarEntries } from '../../calendar';
import { entries as cashflowEntries } from '../../cashflows';
import { entries, profileOf, SIGNATURES, type ExtraDatesProfile } from '../index';
import {
  ALL,
  STRICT_1900,
  STRICT_1904,
  TRANSITIONAL_1900,
  evaluate,
  number,
  value,
} from './extra-eval';

const in1900 = { profile: ALL, calendar: STRICT_1900 };
const in1904 = { profile: ALL, calendar: STRICT_1904 };
const inPart4 = { profile: ALL, calendar: TRANSITIONAL_1900 };
const NOT = (name: string) => `function-not-calculated ${name}`;
/** `actual` within a relative error of 1e-14 of `expected`. */
const near = (actual: number, expected: number) =>
  expect(Math.abs(actual - expected)).toBeLessThanOrEqual(1e-14 * Math.max(1, Math.abs(expected)));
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
      expect(value('PDURATION(Z5,1,2)', options)).toBe(NOT('PDURATION'));
      expect(value('RRI(Z5,1,2)', options)).toBe(NOT('RRI'));
    }
    // A refused call evaluates no argument: its work does not depend on them.
    const steps = (text: string) => evaluate(text, { calendar: STRICT_1900 }).steps;
    for (const name of ['PDURATION', 'RRI'])
      expect(steps(`${name}(1+1+1+1+1,1,2)`)).toBe(steps(`${name}(1,1,2)`));
    expect(steps('DAYS(1+1+1+1+1,1)')).toBe(steps('DAYS(1,1)'));
    // A profile of one function enables that one only.
    const days = profileOf(['DAYS']);
    expect(value('DAYS(38733,38719)', { profile: days, calendar: STRICT_1900 })).toBe('14');
    expect(value('ISOWEEKNUM(38733)', { profile: days, calendar: STRICT_1900 })).toBe(
      NOT('ISOWEEKNUM')
    );
    expect(value('RRI(1,100,110)', { profile: days })).toBe(NOT('RRI'));
  });

  test('the date functions need the calendar of the workbook', () => {
    expect(value('DAYS(38733,38719)', { profile: ALL })).toBe(NOT('DAYS'));
    expect(value('ISOWEEKNUM(38719)', { profile: ALL })).toBe(NOT('ISOWEEKNUM'));
    // The growth functions read no calendar.
    expect(number('RRI(1,100,110)', { profile: ALL })).toBeCloseTo(0.1, 14);
  });

  test('each signature text is fixed, and the map holds exactly the four names', () => {
    expect(Object.keys(SIGNATURES)).toEqual(['DAYS', 'ISOWEEKNUM', 'PDURATION', 'RRI']);
    expect([...entries().keys()]).toEqual(['DAYS', 'ISOWEEKNUM', 'PDURATION', 'RRI']);
    expect(Object.isFrozen(SIGNATURES)).toBe(true);
  });

  test('the saved spelling with the prefix _xlfn. names the same entry', () => {
    expect(value('_xlfn.DAYS(38733,38719)', in1900)).toBe('14');
    expect(value('_xlfn.ISOWEEKNUM(38719)', in1900)).toBe('1');
    expect(value('_xlfn.PDURATION(-0.5,100,25)', in1900)).toBe('2');
    expect(value('_xlfn.RRI(1,100,125)', in1900)).toBe('0.25');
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

describe('PDURATION', () => {
  test('the periods of pv*(1+rate)^n = fv', () => {
    near(number('PDURATION(0.1,100,121)', in1900), 2);
    near(number('PDURATION(0.025,2000,2200)', in1900), Math.log(1.1) / Math.log(1.025));
    near(number('PDURATION(0.1,121,100)', in1900), -2);
    expect(value('PDURATION(-0.5,100,25)', in1900)).toBe('2');
    expect(value('PDURATION(0.1,7,7)', in1900)).toBe('0');
    // A ratio past the range of a double: 600 ln 10 / ln 1.1.
    near(number('PDURATION(0.1,1E-300,1E300)', in1900), (600 * Math.LN10) / Math.log(1.1));
  });

  test('the same value as NPER(rate, 0, -pv, fv) of the cash flow family', () => {
    const more = cashflowEntries();
    for (const [rate, pv, fv] of [
      [0.1, 100, 121],
      [0.004, 2500, 9000],
      [-0.2, 50, 3],
    ])
      expect(value(`PDURATION(${rate},${pv},${fv})`, { ...in1900, more })).toBe(
        value(`NPER(${rate},0,${-pv!},${fv})`, { ...in1900, more })
      );
  });

  test('values outside the domain of one real solution are open', () => {
    for (const args of ['0,1,2', '-1,1,2', '-2,1,2', '0.1,0,2', '0.1,-1,2', '0.1,1,0', '0.1,1,-2'])
      expect(open(`PDURATION(${args})`)).toEqual([NOT('PDURATION'), ['domain']]);
  });

  test('errors and coercions of the numbers', () => {
    expect(value('PDURATION(Z5,Z4,1)', in1900)).toBe('#N/A');
    expect(value('PDURATION(Z4,1,2)', in1900)).toBe('#VALUE!');
    // TRUE is 1 and the text "2" is 2: ln(2)/ln(2).
    expect(value('PDURATION(Z2,1,Z3)', in1900)).toBe('1');
    expect(value('PDURATION({1,9},1,2)', in1900)).toBe('1');
  });
});

describe('RRI', () => {
  test('the rate of pv*(1+rate)^n = fv', () => {
    near(number('RRI(2,100,121)', in1900), 0.1);
    near(number('RRI(1,100,110)', in1900), 0.1);
    near(number('RRI(96,10000,11000)', in1900), Math.pow(1.1, 1 / 96) - 1);
    near(number('RRI(2,121,100)', in1900), 1 / 1.1 - 1);
    near(number('RRI(2.5,100,121)', in1900), Math.pow(1.21, 0.4) - 1);
    expect(value('RRI(3,7,7)', in1900)).toBe('0');
  });

  test('the root that RATE(n, 0, -pv, fv) of the cash flow family converges to', () => {
    const more = cashflowEntries();
    for (const [n, pv, fv] of [
      [2, 100, 121],
      [96, 10000, 11000],
      [10, 500, 400],
    ]) {
      const rri = number(`RRI(${n},${pv},${fv})`, { ...in1900, more });
      const rate = number(`RATE(${n},0,${-pv!},${fv})`, { ...in1900, more });
      // RATE settles at a relative change of 1e-13 (`SETTLED`).
      expect(Math.abs(rri - rate)).toBeLessThanOrEqual(1e-12 * Math.max(1, Math.abs(rate)));
    }
  });

  test('values outside the domain, and results past the range of a double, are open', () => {
    for (const args of ['0,1,2', '-1,1,2', '1,0,2', '1,-1,2', '1,1,0', '1,1,-2'])
      expect(open(`RRI(${args})`)).toEqual([NOT('RRI'), ['domain']]);
    expect(open('RRI(1,1E-300,1E300)')).toEqual([NOT('RRI'), ['range']]);
    expect(open('RRI(1E-300,1,2)')).toEqual([NOT('RRI'), ['range']]);
    // A quotient past the range of a double over many periods still has its rate.
    near(number('RRI(1E6,1E-300,1E300)', in1900), Math.expm1((600 * Math.LN10) / 1e6));
  });

  test('errors and coercions of the numbers', () => {
    expect(value('RRI(1,Z5,Z4)', in1900)).toBe('#N/A');
    expect(value('RRI(Z4,1,2)', in1900)).toBe('#VALUE!');
    expect(value('RRI(Z3,1,4)', in1900)).toBe('1');
  });
});

describe('work and composition', () => {
  test('each call does a fixed amount of work, whatever its values', () => {
    const steps = (text: string) => evaluate(text, in1900).steps;
    expect(steps('DAYS(2958465,693593)')).toBe(steps('DAYS(2,1)'));
    expect(steps('ISOWEEKNUM(2958465)')).toBe(steps('ISOWEEKNUM(2)'));
    expect(steps('PDURATION(1E-9,1E-300,1E300)')).toBe(steps('PDURATION(0.1,1,2)'));
    expect(steps('RRI(1E300,1E-300,1E300)')).toBe(steps('RRI(1,1,2)'));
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
