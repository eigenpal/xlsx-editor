/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// NETWORKDAYS (ECMA-376 Part 1, 18.17.7.226), NETWORKDAYS.INTL (18.17.7.227), WORKDAY
// (18.17.7.347) and WORKDAY.INTL (18.17.7.348). January 2006 begins on a Sunday (38718); E1:E2
// hold 2006-01-02 and 2006-01-16, two Mondays. Each expected count is a count of the days.
import { describe, expect, test } from 'bun:test';
import { STRICT_1900, STRICT_1904, TRANSITIONAL_1900, at, calc } from './harness';

const s1900 = at(STRICT_1900);
const t1900 = at(TRANSITIONAL_1900);
const s1904 = at(STRICT_1904);

const JAN = 'DATE(2006,1,1),DATE(2006,1,31)';

describe('NETWORKDAYS (18.17.7.226)', () => {
  test('working days between two dates, both counted', () => {
    expect(s1900(`NETWORKDAYS(${JAN})`)).toBe('22');
    expect(s1900(`NETWORKDAYS(${JAN},E1:E2)`)).toBe('20');
    expect(s1900(`NETWORKDAYS(${JAN},{38719,38733})`)).toBe('20');
    expect(s1900('NETWORKDAYS(DATE(2006,1,31),DATE(2006,1,1))')).toBe('-22');
    expect(s1900('NETWORKDAYS(DATE(2006,1,1),DATE(2006,1,1))')).toBe('0');
    expect(s1900('NETWORKDAYS(DATE(2006,1,2),DATE(2006,1,2))')).toBe('1');
    expect(s1900('NETWORKDAYS(DATE(2006,1,2),DATE(2006,1,2),E1)')).toBe('0');
    expect(s1904('NETWORKDAYS(37256,37286)')).toBe('22');
    // Serial 0 is 1899-12-30 in the strict class.
    expect(s1900('NETWORKDAYS(Z1,DATE(2006,1,31),E1:E2)')).toBe('27675');
    expect(s1900('NETWORKDAYS(DATE(2006,1,1),Z1,E1:E2)')).toBe('-27655');
  });

  test('each holiday counts once, on a working day, inside the span', () => {
    expect(s1900(`NETWORKDAYS(${JAN},{38719,38719,38733})`)).toBe('20');
    expect(s1900(`NETWORKDAYS(${JAN},38718)`)).toBe('22');
    expect(s1900(`NETWORKDAYS(${JAN},{38700,38800})`)).toBe('22');
    expect(s1900(`NETWORKDAYS(${JAN},38719.9)`)).toBe('21');
    expect(s1900(`NETWORKDAYS(DATE(2006,1,31),DATE(2006,1,1),E1:E2)`)).toBe('-20');
  });

  test('holidays of cells, of an array and of one value', () => {
    // An empty cell is no holiday. No text states what a text cell is.
    expect(s1900(`NETWORKDAYS(${JAN},B1:B2)`)).toBe('function-not-calculated NETWORKDAYS');
    expect(s1900(`NETWORKDAYS(${JAN},F1:F3)`)).toBe('function-not-calculated NETWORKDAYS');
    expect(s1900(`NETWORKDAYS(${JAN},E1:E3)`)).toBe('20');
    expect(s1900(`NETWORKDAYS(${JAN},Z1)`)).toBe('22');
    expect(s1900(`NETWORKDAYS(${JAN},)`)).toBe('22');
    // A text of an array or of one value is a date text.
    expect(s1900(`NETWORKDAYS(${JAN},{"2006-01-02","2006-01-16"})`)).toBe('20');
    expect(s1900(`NETWORKDAYS(${JAN},"2006-01-02")`)).toBe('21');
    expect(s1900(`NETWORKDAYS(${JAN},{"2006/1/2","2006/1/16"})`)).toBe('text-conversion');
    expect(s1900(`NETWORKDAYS(${JAN},{"x"})`)).toBe('#VALUE!');
    expect(s1900(`NETWORKDAYS(${JAN},{38719,#N/A})`)).toBe('#N/A');
    expect(s1900(`NETWORKDAYS(${JAN},Z5)`)).toBe('#N/A');
    expect(s1900(`NETWORKDAYS(${JAN},{38719,TRUE})`)).toBe('function-not-calculated NETWORKDAYS');
    expect(s1900(`NETWORKDAYS(${JAN},Z2)`)).toBe('function-not-calculated NETWORKDAYS');
    expect(s1900(`NETWORKDAYS(${JAN},2958466)`)).toBe('function-not-calculated NETWORKDAYS');
    expect(calc(`NETWORKDAYS(${JAN},G1)`).value).toStartWith('input-not-calculated');
  });

  test('the dates, the range and the coercions', () => {
    // The day of each date is its floor: 38718.9 is Sunday 1 January.
    expect(s1900('NETWORKDAYS(38718.9,38720.1)')).toBe('2');
    expect(s1900('NETWORKDAYS("2006-01-01","2006-01-31")')).toBe('22');
    expect(s1900('NETWORKDAYS(Z3,DATE(2006,1,31),E1:E2)')).toBe('27675');
    expect(s1900('NETWORKDAYS(Y1:Y3,DATE(2006,1,31),E1:E2)')).toBe('27675');
    expect(s1900('NETWORKDAYS(Z4,1)')).toBe('#VALUE!');
    expect(s1900('NETWORKDAYS(1,Z5)')).toBe('#N/A');
    expect(s1900('NETWORKDAYS(1,2958466)')).toBe('#NUM!');
    expect(s1900('NETWORKDAYS(-693594,1)')).toBe('#NUM!');
    expect(s1900('NETWORKDAYS(1)')).toBe('function-not-calculated NETWORKDAYS');
    expect(s1900('NETWORKDAYS(,1)')).toBe('function-not-calculated NETWORKDAYS');
  });

  test('the whole range of a date system takes a few steps', () => {
    const r = calc('NETWORKDAYS(-693593,2958465,E1:E2)');
    expect(r.value).toBe('2608613');
    expect(r.steps).toBeLessThan(100);
    expect(s1900('NETWORKDAYS(-693593,2958465)')).toBe('2608615');
  });

  test('the 1900 date systems before 1900-03-01', () => {
    expect(t1900('NETWORKDAYS(61,91)')).toBe('22');
    expect(s1900('NETWORKDAYS(61,91)')).toBe('22');
    expect(t1900('NETWORKDAYS(1,91)')).toBe('function-not-calculated NETWORKDAYS');
    expect(t1900('NETWORKDAYS(91,1)')).toBe('function-not-calculated NETWORKDAYS');
    expect(t1900('NETWORKDAYS(61,91,30)')).toBe('function-not-calculated NETWORKDAYS');
  });
});

describe('NETWORKDAYS.INTL (18.17.7.227)', () => {
  test('a weekend number', () => {
    expect(s1900(`NETWORKDAYS.INTL(${JAN})`)).toBe('22');
    expect(s1900(`NETWORKDAYS.INTL(${JAN},1)`)).toBe('22');
    // 7 is Friday and Saturday; 11 Sunday only; 17 Saturday only.
    expect(s1900(`NETWORKDAYS.INTL(${JAN},7)`)).toBe('23');
    expect(s1900(`NETWORKDAYS.INTL(${JAN},7,E1:E2)`)).toBe('21');
    expect(s1900(`NETWORKDAYS.INTL(${JAN},11)`)).toBe('26');
    expect(s1900(`NETWORKDAYS.INTL(${JAN},17)`)).toBe('27');
    expect(s1900(`NETWORKDAYS.INTL(${JAN},2)`)).toBe('21');
    expect(s1900('NETWORKDAYS.INTL(Z1,DATE(2006,1,31),7,E1:E2)')).toBe('27676');
    expect(s1900('NETWORKDAYS.INTL(DATE(2006,1,1),Z1,7,E1:E2)')).toBe('-27656');
  });

  test('a weekend string, from Monday', () => {
    expect(s1900(`NETWORKDAYS.INTL(${JAN},"0000011")`)).toBe('22');
    expect(s1900(`NETWORKDAYS.INTL(${JAN},"0000000")`)).toBe('31');
    expect(s1900(`NETWORKDAYS.INTL(${JAN},"1111111")`)).toBe('0');
    expect(s1900(`NETWORKDAYS.INTL(${JAN},"0000001")`)).toBe('26');
    expect(s1900(`NETWORKDAYS.INTL(${JAN},"1000000",E1:E2)`)).toBe('26');
  });

  test('a weekend outside the tables', () => {
    const refused = 'function-not-calculated NETWORKDAYS.INTL';
    for (const weekend of ['0', '8', '18', '10', '-1', '"000001"', '"00000011"', '"0000012"', '""'])
      expect(s1900(`NETWORKDAYS.INTL(${JAN},${weekend})`)).toBe(refused);
    for (const cell of ['Z1', 'Z3', 'Z4'])
      expect(s1900(`NETWORKDAYS.INTL(${JAN},${cell},E1:E2)`)).toBe(refused);
    expect(s1900(`NETWORKDAYS.INTL(${JAN},Z5,E1:E2)`)).toBe('#N/A');
    // TRUE is weekend 1.
    expect(s1900(`NETWORKDAYS.INTL(${JAN},Z2,E1:E2)`)).toBe('20');
    expect(s1900(`NETWORKDAYS.INTL(${JAN},{7})`)).toBe('23');
    expect(s1900(`NETWORKDAYS.INTL(${JAN},1.5)`)).toBe('function-not-calculated NETWORKDAYS.INTL');
    expect(s1900(`NETWORKDAYS.INTL(${JAN},Y1:Y3,E1:E2)`)).toBe(
      'function-not-calculated NETWORKDAYS.INTL'
    );
    expect(s1900(`NETWORKDAYS.INTL(${JAN},{1,2})`)).toBe(
      'function-not-calculated NETWORKDAYS.INTL'
    );
    expect(s1900(`NETWORKDAYS.INTL(${JAN},,E1:E2)`)).toBe('20');
  });
});

describe('WORKDAY (18.17.7.347)', () => {
  test('the date some working days away', () => {
    expect(s1900('WORKDAY(DATE(2006,1,1),10)')).toBe('38730');
    expect(s1900('WORKDAY(DATE(2006,1,1),10,E1:E2)')).toBe('38734');
    expect(s1900('WORKDAY(DATE(2006,1,1),10,)')).toBe('38730');
    expect(s1900('WORKDAY(DATE(2006,1,1),-10)')).toBe('38705');
    expect(s1900('WORKDAY(DATE(2006,1,1),0)')).toBe('38718');
    expect(s1900('WORKDAY(Z1,10,E1:E2)')).toBe('13');
    expect(s1900('WORKDAY(Z3,10,E1:E2)')).toBe('16');
    expect(s1900('WORKDAY(-1,1)')).toBe('2');
    expect(s1904('WORKDAY(37256,10)')).toBe('37268');
  });

  test('holidays move the date past them', () => {
    expect(s1900('WORKDAY(DATE(2006,1,1),1,{38721,38719,38720,38719})')).toBe('38722');
    expect(s1900('WORKDAY(DATE(2006,1,17),-1,E1:E2)')).toBe('38730');
    expect(s1900('WORKDAY(DATE(2006,1,1),1,38718)')).toBe('38719');
    expect(s1900('WORKDAY(DATE(2006,1,1),10,B1:B2)')).toBe('function-not-calculated WORKDAY');
    expect(s1900('WORKDAY(DATE(2006,1,1),10,{"2006-01-02","2006-01-16"})')).toBe('38734');
    expect(s1900('WORKDAY(DATE(2006,1,1),1,2958466)')).toBe('#NUM!');
    expect(s1900('WORKDAY(DATE(2006,1,1),1,"9999-12-31T00:00")')).toBe('38719');
    expect(s1900('WORKDAY(DATE(2006,1,1),1,{38719,#DIV/0!})')).toBe('#DIV/0!');
  });

  test('the start and the offset truncate toward zero', () => {
    expect(s1900('WORKDAY(DATE(2006,1,1),10.9)')).toBe('38730');
    expect(s1900('WORKDAY(38718.9,1)')).toBe('38719');
    expect(s1900('WORKDAY(DATE(2006,1,1),Z2,E1:E2)')).toBe('38720');
    expect(s1900('WORKDAY(DATE(2006,1,1),Z3,E1:E2)')).toBe('38721');
    expect(s1900('WORKDAY(DATE(2006,1,1),Z1,E1:E2)')).toBe('38718');
    expect(s1900('WORKDAY(DATE(2006,1,1),-0.9)')).toBe('38718');
  });

  test('the range of the date system', () => {
    // 9999-12-31 is a Friday.
    expect(s1900('WORKDAY(2958464,1)')).toBe('2958465');
    expect(s1900('WORKDAY(2958465,1)')).toBe('#NUM!');
    expect(s1900('WORKDAY(2958466,0)')).toBe('#NUM!');
    expect(s1900('WORKDAY(1,1e7)')).toBe('#NUM!');
    expect(s1900('WORKDAY(1,1e300)')).toBe('#NUM!');
    const far = calc('WORKDAY(1,2000000)');
    expect(far.value).toBe('2799999');
    expect(far.steps).toBeLessThan(100);
    expect(s1900('WORKDAY(2958465,-2000000)')).toBe('158465');
  });

  test('the errors and the 1900 date systems', () => {
    expect(s1900('WORKDAY(Z4,10)')).toBe('#VALUE!');
    expect(s1900('WORKDAY(Z5,Z4)')).toBe('#N/A');
    expect(s1900('WORKDAY(1,Z4)')).toBe('#VALUE!');
    expect(s1900('WORKDAY(1)')).toBe('function-not-calculated WORKDAY');
    expect(t1900('WORKDAY(61,1)')).toBe('62');
    expect(t1900('WORKDAY(61,-1)')).toBe('function-not-calculated WORKDAY');
    expect(t1900('WORKDAY(30,1)')).toBe('function-not-calculated WORKDAY');
    expect(s1900('WORKDAY(61,-1)')).toBe('60');
  });
});

describe('WORKDAY.INTL (18.17.7.348)', () => {
  test('a weekend number or string', () => {
    expect(s1900('WORKDAY.INTL(DATE(2006,1,1),10)')).toBe('38730');
    expect(s1900('WORKDAY.INTL(DATE(2006,1,1),10,)')).toBe('38730');
    expect(s1900('WORKDAY.INTL(DATE(2006,1,1),10,7)')).toBe('38732');
    expect(s1900('WORKDAY.INTL(DATE(2006,1,1),10,7,E1:E2)')).toBe('38734');
    expect(s1900('WORKDAY.INTL(DATE(2006,1,1),10,11)')).toBe('38729');
    expect(s1900('WORKDAY.INTL(Z1,10,7,E1:E2)')).toBe('12');
    expect(s1900('WORKDAY.INTL(DATE(2006,1,1),10,"0000110")')).toBe('38732');
    expect(s1900('WORKDAY.INTL(DATE(2006,1,1),3,"0000000")')).toBe('38721');
  });

  test('a weekend of all days or outside the tables', () => {
    for (const call of ['10,"1111111"', '0,"1111111"', '10,8', '10,"111111"', '10,2.5'])
      expect(s1900(`WORKDAY.INTL(DATE(2006,1,1),${call})`)).toBe(
        'function-not-calculated WORKDAY.INTL'
      );
  });
});
