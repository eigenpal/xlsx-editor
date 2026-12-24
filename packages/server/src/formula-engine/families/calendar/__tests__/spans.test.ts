/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// DATEDIF (ECMA-376 Part 1, 18.17.7.75), DAYS360 (18.17.7.79) and YEARFRAC (18.17.7.352).
import { describe, expect, test } from 'bun:test';
import { STRICT_1900, STRICT_1904, TRANSITIONAL_1900, at } from './harness';

const s1900 = at(STRICT_1900);
const t1900 = at(TRANSITIONAL_1900);
const s1904 = at(STRICT_1904);

const span = (a: string, b: string) => `DATE(${a}),DATE(${b})`;

describe('DATEDIF (18.17.7.75)', () => {
  test('the examples of the subclause and the other units', () => {
    expect(s1900(`DATEDIF(${span('2001,1,1', '2003,1,1')},"Y")`)).toBe('2');
    expect(s1900(`DATEDIF(${span('2001,6,1', '2002,8,15')},"D")`)).toBe('440');
    expect(s1900(`DATEDIF(${span('2001,6,1', '2002,8,15')},"YD")`)).toBe('75');
    expect(s1900(`DATEDIF(${span('2001,6,1', '2002,8,15')},"MD")`)).toBe('14');
    expect(s1900(`DATEDIF(${span('2001,6,1', '2002,8,15')},"M")`)).toBe('14');
    expect(s1900(`DATEDIF(${span('2001,6,1', '2002,8,15')},"YM")`)).toBe('2');
    expect(s1904(`DATEDIF(${span('2001,6,1', '2002,8,15')},"D")`)).toBe('440');
  });

  test('complete years and months', () => {
    expect(s1900(`DATEDIF(${span('2001,1,2', '2003,1,1')},"Y")`)).toBe('1');
    expect(s1900(`DATEDIF(${span('2001,1,31', '2001,2,28')},"M")`)).toBe('0');
    expect(s1900(`DATEDIF(${span('2000,2,29', '2001,2,28')},"Y")`)).toBe('0');
    expect(s1900(`DATEDIF(${span('2000,2,29', '2001,3,1')},"Y")`)).toBe('1');
  });

  test('MD, YM and YD when the day of the end comes first', () => {
    // MD ignores the months, so no month gives the days to borrow.
    for (const dates of [span('2001,1,15', '2001,3,10'), span('2001,1,31', '2001,3,1')])
      expect(s1900(`DATEDIF(${dates},"MD")`)).toBe('function-not-calculated DATEDIF');
    expect(s1900(`DATEDIF(${span('2001,1,15', '2001,3,15')},"MD")`)).toBe('0');
    expect(s1900(`DATEDIF(${span('2001,12,1', '2002,1,15')},"YD")`)).toBe('45');
    expect(s1900(`DATEDIF(${span('2000,2,29', '2004,3,1')},"YD")`)).toBe('1');
    // A 29 February in a year that has none, and YM with a day of the end before the start.
    expect(s1900(`DATEDIF(${span('2000,2,29', '2001,3,1')},"YD")`)).toBe(
      'function-not-calculated DATEDIF'
    );
    expect(s1900(`DATEDIF(${span('2001,1,31', '2001,3,1')},"YM")`)).toBe(
      'function-not-calculated DATEDIF'
    );
  });

  test('the order, the unit and the coercions', () => {
    expect(s1900(`DATEDIF(${span('2003,1,1', '2001,1,1')},"Y")`)).toBe('#NUM!');
    expect(s1900(`DATEDIF(${span('2001,1,1', '2001,1,1')},"D")`)).toBe('#NUM!');
    expect(s1900(`DATEDIF(${span('2001,1,1', '2003,1,1')},"y")`)).toBe('2');
    expect(s1900(`DATEDIF(${span('2001,6,1', '2002,8,15')},"md")`)).toBe('14');
    expect(s1900(`DATEDIF(${span('2001,1,1', '2003,1,1')},"X")`)).toBe('#NUM!');
    expect(s1900(`DATEDIF(${span('2001,1,1', '2003,1,1')},"")`)).toBe('#NUM!');
    expect(s1900(`DATEDIF(${span('2001,1,1', '2003,1,1')},1)`)).toBe('#NUM!');
    expect(s1900(`DATEDIF(${span('2001,1,1', '2003,1,1')},TRUE)`)).toBe('text-conversion');
    expect(s1900('DATEDIF(1.9,2.9,"D")')).toBe('1');
    expect(s1900('DATEDIF(-0.5,1,"D")')).toBe('1');
    expect(s1900('DATEDIF("2001-06-01","2002-08-15","D")')).toBe('440');
    expect(s1900('DATEDIF(1,2958466,"D")')).toBe('#NUM!');
    expect(s1900('DATEDIF(Z4,2,"D")')).toBe('#VALUE!');
    expect(s1900('DATEDIF(1,Z5,Z4)')).toBe('#N/A');
    expect(s1900('DATEDIF(1,2,)')).toBe('function-not-calculated DATEDIF');
  });

  test('the 1900 date systems before 1900-03-01', () => {
    expect(s1900('DATEDIF(1,61,"D")')).toBe('60');
    expect(t1900('DATEDIF(61,91,"D")')).toBe('30');
    expect(t1900('DATEDIF(1,61,"M")')).toBe('2');
    expect(t1900('DATEDIF(1,61,"D")')).toBe('function-not-calculated DATEDIF');
    expect(t1900('DATEDIF(1,61,"YD")')).toBe('function-not-calculated DATEDIF');
    expect(t1900('DATEDIF(30,61,"D")')).toBe('function-not-calculated DATEDIF');
  });
});

describe('DAYS360 (18.17.7.79)', () => {
  test('the examples of the subclause', () => {
    expect(s1900(`DAYS360(${span('2002,2,3', '2005,5,31')})`)).toBe('1198');
    expect(s1900(`DAYS360(${span('2005,5,31', '2002,2,3')})`)).toBe('-1197');
    expect(s1900(`DAYS360(${span('2002,2,3', '2005,5,31')},FALSE)`)).toBe('1198');
    expect(s1900(`DAYS360(${span('2002,2,3', '2005,5,31')},TRUE)`)).toBe('1197');
    expect(s1904(`DAYS360(${span('2002,2,3', '2005,5,31')})`)).toBe('1198');
  });

  test('the rules of each method as the subclause writes them', () => {
    // U.S.: an end on the 31st moves to the 1st of the next month if the start is before the 30th.
    expect(s1900(`DAYS360(${span('2006,2,28', '2006,3,31')})`)).toBe('33');
    expect(s1900(`DAYS360(${span('2006,2,28', '2006,3,31')},TRUE)`)).toBe('32');
    expect(s1900(`DAYS360(${span('2006,1,30', '2006,3,31')})`)).toBe('60');
    expect(s1900(`DAYS360(${span('2006,12,15', '2006,12,31')})`)).toBe('16');
    expect(s1900(`DAYS360(${span('2006,1,31', '2006,2,28')})`)).toBe('28');
    expect(s1900(`DAYS360(${span('2004,2,29', '2004,3,31')})`)).toBe('32');
  });

  test('the method, the day and the coercions', () => {
    expect(s1900(`DAYS360(${span('2002,2,3', '2005,5,31')},)`)).toBe('1198');
    expect(s1900(`DAYS360(${span('2002,2,3', '2005,5,31')},1)`)).toBe('1197');
    expect(s1900(`DAYS360(${span('2002,2,3', '2005,5,31')},Z1)`)).toBe('1198');
    expect(s1900(`DAYS360(${span('2002,2,3', '2005,5,31')},"TRUE")`)).toBe('text-conversion');
    // 18.17.4.2: -0.5 is the day of -1, 1899-12-29.
    expect(s1900('DAYS360(-0.5,1)')).toBe('2');
    expect(s1900('DAYS360(0,31)')).toBe('30');
    expect(s1900('DAYS360(1,2958466)')).toBe('#NUM!');
    expect(s1900('DAYS360(Z4,1)')).toBe('#VALUE!');
    expect(s1900('DAYS360(Z5,Z4)')).toBe('#N/A');
    expect(s1900('DAYS360(1)')).toBe('function-not-calculated DAYS360');
    expect(t1900('DAYS360(1,61)')).toBe('60');
    expect(t1900('DAYS360(2,61)')).toBe('function-not-calculated DAYS360');
  });
});

describe('YEARFRAC (18.17.7.352)', () => {
  test('the examples of the subclause', () => {
    expect(s1900(`YEARFRAC(${span('2006,1,1', '2006,3,26')})`)).toBe(String(85 / 360));
    expect(s1900(`YEARFRAC(${span('2006,3,26', '2006,1,1')})`)).toBe(String(85 / 360));
    expect(s1900(`YEARFRAC(${span('2006,1,1', '2006,7,1')})`)).toBe('0.5');
    expect(s1900(`YEARFRAC(${span('2006,1,1', '2007,9,1')})`)).toBe(String(600 / 360));
    expect(s1900(`YEARFRAC(${span('2006,1,1', '2006,7,1')},0)`)).toBe('0.5');
    expect(s1900(`YEARFRAC(${span('2006,1,1', '2006,7,1')},1)`)).toBe(String(181 / 365));
    expect(s1900(`YEARFRAC(${span('2006,1,1', '2006,7,1')},2)`)).toBe(String(181 / 360));
    expect(s1900(`YEARFRAC(${span('2006,1,1', '2006,7,1')},3)`)).toBe(String(181 / 365));
    expect(s1900(`YEARFRAC(${span('2006,1,1', '2006,7,1')},4)`)).toBe('0.5');
    // 730 days over the average of 2004, 2005 and 2006: 1096 / 3 days.
    expect(s1900(`YEARFRAC(${span('2004,3,1', '2006,3,1')},1)`)).toBe(String(730 / (1096 / 3)));
  });

  test('basis 1 at one year and less', () => {
    // Both lengths of the year agree: 366 in one leap year with its 29 February, 365 in others.
    expect(s1900(`YEARFRAC(${span('2004,1,1', '2004,3,1')},1)`)).toBe(String(60 / 366));
    expect(s1900(`YEARFRAC(${span('2004,2,29', '2004,6,1')},1)`)).toBe(String(93 / 366));
    expect(s1900(`YEARFRAC(${span('2005,3,1', '2006,3,1')},1)`)).toBe('1');
    expect(s1900(`YEARFRAC(${span('2005,11,1', '2006,2,1')},1)`)).toBe(String(92 / 365));
    // They differ: no example or record selects one, in either order of the dates.
    for (const [a, b] of [
      ['2004,3,1', '2004,6,1'],
      ['2004,1,1', '2004,2,1'],
      ['2003,12,31', '2004,3,1'],
      ['2003,6,1', '2004,2,1'],
      ['2004,3,1', '2005,2,1'],
      ['2004,3,1', '2005,3,1'],
      ['2004,1,1', '2005,1,1'],
    ] as const) {
      const refused = 'function-not-calculated YEARFRAC';
      expect([a, b, s1900(`YEARFRAC(${span(a, b)},1)`)]).toEqual([a, b, refused]);
      expect([b, a, s1904(`YEARFRAC(${span(b, a)},1)`)]).toEqual([b, a, refused]);
    }
    // More than one year takes the average, as the example of the subclause does.
    expect(s1900(`YEARFRAC(${span('2004,2,1', '2005,3,1')},1)`)).toBe(String(394 / 365.5));
    // The other bases do not depend on the length of the year.
    expect(s1900(`YEARFRAC(${span('2004,3,1', '2004,6,1')},3)`)).toBe(String(92 / 365));
  });

  test('bases 0 and 4 with the end of February, as the subclause writes them', () => {
    expect(s1900(`YEARFRAC(${span('2006,1,31', '2006,2,28')},0)`)).toBe(String(30 / 360));
    expect(s1900(`YEARFRAC(${span('2006,2,28', '2006,3,31')},0)`)).toBe(String(31 / 360));
    expect(s1900(`YEARFRAC(${span('2006,2,28', '2006,3,31')},4)`)).toBe(String(30 / 360));
    expect(s1900(`YEARFRAC(${span('2006,1,30', '2006,3,31')},0)`)).toBe(String(60 / 360));
  });

  test('the basis, the order and the coercions', () => {
    expect(s1900(`YEARFRAC(${span('2006,1,1', '2006,7,1')},)`)).toBe('0.5');
    expect(s1900(`YEARFRAC(${span('2006,1,1', '2006,7,1')},4.9)`)).toBe('0.5');
    expect(s1900(`YEARFRAC(${span('2006,1,1', '2006,7,1')},5)`)).toBe('#NUM!');
    expect(s1900(`YEARFRAC(${span('2006,1,1', '2006,7,1')},-1)`)).toBe('#NUM!');
    expect(s1900(`YEARFRAC(${span('2006,1,1', '2006,7,1')},Z4)`)).toBe('#VALUE!');
    expect(s1900('YEARFRAC(38718,38718,1)')).toBe('0');
    // Each date truncates toward zero: -0.5 is day 0.
    expect(s1900('YEARFRAC(-0.5,1,3)')).toBe(String(1 / 365));
    expect(s1900('YEARFRAC(1,2958466)')).toBe('#NUM!');
    expect(s1900('YEARFRAC(Z4,1)')).toBe('#VALUE!');
    expect(s1900('YEARFRAC(Z5,Z4)')).toBe('#N/A');
    expect(s1900('YEARFRAC(1)')).toBe('function-not-calculated YEARFRAC');
    expect(t1900('YEARFRAC(1,61,0)')).toBe(String(60 / 360));
    expect(t1900('YEARFRAC(1,61,3)')).toBe('function-not-calculated YEARFRAC');
    expect(t1900('YEARFRAC(61,426,3)')).toBe('1');
  });
});
