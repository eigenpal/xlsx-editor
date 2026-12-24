/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The options of the calendar family: the explicit calendar, the reader of an explicit locale,
// the now of the run; and the work that each call counts on the run counter.
import { describe, expect, test } from 'bun:test';
import type { MemoryCell } from '../../../__tests__/memory-source';
import { entries, type DateTextReader } from '../index';
import { GRID, STRICT_1900, STRICT_1904, TRANSITIONAL_1900, calc } from './harness';

const NAMES = [
  'DATE',
  'DATEDIF',
  'DATEVALUE',
  'DAY',
  'DAYS360',
  'EDATE',
  'EOMONTH',
  'HOUR',
  'MINUTE',
  'MONTH',
  'NETWORKDAYS',
  'NETWORKDAYS.INTL',
  'SECOND',
  'TIME',
  'TIMEVALUE',
  'WEEKDAY',
  'WEEKNUM',
  'WORKDAY',
  'WORKDAY.INTL',
  'YEAR',
  'YEARFRAC',
];

/** A reader of a day-first locale with `/`, and two words for a time. */
const dayFirst: DateTextReader = (text) => {
  if (text === 'noon') return { time: { hours: 12, minutes: 0, seconds: 0 } };
  if (text === 'soon') return 'ambiguous';
  if (text === 'never') return 'invalid';
  if (text === 'bad') return { date: { month: 13, day: 1 } };
  if (text === 'empty') return {};
  const parts = text.split('/').map(Number);
  if (parts.length === 2) return { date: { day: parts[0]!, month: parts[1]! } };
  if (parts.length === 3) return { date: { day: parts[0]!, month: parts[1]!, year: parts[2]! } };
  return undefined;
};

describe('the entries of the family', () => {
  test('one entry for each name, and no other', () => {
    expect([...entries({ calendar: STRICT_1900 }).keys()].sort()).toEqual(NAMES);
    expect([...entries().keys()].sort()).toEqual(NAMES);
  });

  test('with no calendar each call is refused before it reads an argument', () => {
    for (const name of NAMES) {
      const r = calc(`${name}(G1,1/0,Z5)`, {});
      expect(r.value).toBe(`function-not-calculated ${name}`);
    }
    // The refusal reads no cell: a formula cell argument would be an input.
    expect(calc('DAY(G1)', {})).toMatchObject({ value: 'function-not-calculated DAY', inputs: [] });
    expect(calc('DAY(G1)').inputs).toHaveLength(1);
    expect(calc('IF(TRUE,1,DAY(1))', {}).value).toBe('1');
  });

  test('the other functions of the engine stay in the evaluation', () => {
    expect(calc('SUM(DAY(38719),MONTH(38719))').value).toBe('3');
    expect(calc('IFERROR(DATE(-1,1,1),"none")').value).toBe('"none"');
    expect(calc('TODAY()', { calendar: STRICT_1900, now: 38719.5 }).value).toBe('38719');
  });
});

describe('the reader of an explicit locale', () => {
  const s1900 = (text: string, now?: number) =>
    calc(text, { calendar: STRICT_1900, readDateText: dayFirst, ...(now ? { now } : {}) }).value;

  test('a reading of a date or a time', () => {
    expect(s1900('DATEVALUE("2/1/2006")')).toBe('38719');
    expect(s1900('DAY("16/1/2006")')).toBe('16');
    expect(s1900('TIMEVALUE("noon")')).toBe('0.5');
    expect(s1900('HOUR("noon")')).toBe('12');
    expect(
      calc('DATEVALUE("2/1/2006")', { calendar: STRICT_1904, readDateText: dayFirst }).value
    ).toBe('37257');
    // Holidays of an array: the examples of 18.17.7.226 and 18.17.7.347 give such texts.
    expect(s1900('NETWORKDAYS(DATE(2006,1,1),DATE(2006,1,31),{"2/1/2006","16/1/2006"})')).toBe(
      '20'
    );
    expect(s1900('WORKDAY(DATE(2006,1,1),10,{"2/1/2006","16/1/2006"})')).toBe('38734');
  });

  test('a date with no year takes the year of the now of the run', () => {
    expect(s1900('DATEVALUE("2/1")', 38800.25)).toBe('38719');
    expect(s1900('DATEVALUE("2/1")')).toBe('no-clock');
    expect(s1900('DATEVALUE("2/1")', 9e9)).toBe('no-clock');
  });

  test('an ambiguous, invalid or malformed reading', () => {
    expect(s1900('DATEVALUE("soon")')).toBe('text-conversion');
    expect(s1900('DATEVALUE("never")')).toBe('#VALUE!');
    expect(s1900('DAY("never")')).toBe('#VALUE!');
    expect(s1900('DATEVALUE("bad")')).toBe('text-conversion');
    expect(s1900('DATEVALUE("empty")')).toBe('text-conversion');
    expect(s1900('DATEVALUE("31/2/2006")')).toBe('#VALUE!');
    expect(s1900('DATEVALUE("1/1/1900")')).toBe('2');
    expect(
      calc('DATEVALUE("2/1/1900")', { calendar: TRANSITIONAL_1900, readDateText: dayFirst }).value
    ).toBe('function-not-calculated DATEVALUE');
  });

  test('a text that the reader leaves goes to the lexical forms', () => {
    expect(s1900('DATEVALUE("2006-01-02")')).toBe('38719');
    expect(s1900('DATEVALUE("2 Jan")')).toBe('text-conversion');
  });

  test('the reader sees each text once, after the text is counted', () => {
    const seen: string[] = [];
    const reader: DateTextReader = (text) => {
      seen.push(text);
      return undefined;
    };
    calc('DAY("2006-01-02")+DAY(38719)+DAY("12")', { calendar: STRICT_1900, readDateText: reader });
    expect(seen).toEqual(['2006-01-02']);
    const r = calc('DAY("' + 'x-'.repeat(600) + '")', {
      calendar: STRICT_1900,
      readDateText: reader,
      limits: { maxRunSteps: 1000 },
    });
    expect(r.value).toBe('limit');
    expect(seen).toEqual(['2006-01-02']);
  });
});

describe('the work of a call', () => {
  test('a text argument counts its code units', () => {
    const number = calc('DAY(38719)').steps;
    const text = calc('DAY("2006-01-02")').steps;
    expect(text - number).toBeGreaterThanOrEqual(10);
    const digits = calc('DAY("38719")').steps;
    expect(digits - number).toBeGreaterThanOrEqual(5);
    const unit = calc('DATEDIF(1,400,"Y")').steps;
    const long = calc('DATEDIF(1,400,"YYYYYYYYYY")').steps;
    expect(long - unit).toBeGreaterThanOrEqual(9);
    const weekend = calc('NETWORKDAYS.INTL(1,400,"0000011")').steps;
    expect(weekend - calc('NETWORKDAYS.INTL(1,400,1)').steps).toBeGreaterThanOrEqual(7);
  });

  test('each holiday counts its read and its sort', () => {
    const cells: Record<string, MemoryCell> = { ...GRID };
    for (let row = 1; row <= 400; row += 1) cells[`K${row}`] = 38718 + row;
    const few = calc('NETWORKDAYS(38718,40000,K1:K4)', { calendar: STRICT_1900, cells }).steps;
    const many = calc('NETWORKDAYS(38718,40000,K1:K400)', { calendar: STRICT_1900, cells });
    // 916 working days, of which 286 are holidays of K1:K400.
    expect(calc('NETWORKDAYS(38718,40000)').value).toBe('916');
    expect(many.value).toBe('630');
    expect(many.steps - few).toBeGreaterThan(400 * 2);
    const capped = calc('NETWORKDAYS(38718,40000,K1:K400)', {
      calendar: STRICT_1900,
      cells,
      limits: { maxRunSteps: 500 },
    });
    expect(capped.value).toBe('limit');
    const moved = calc('WORKDAY(38718,300,K1:K400)', {
      calendar: STRICT_1900,
      cells,
      limits: { maxRunSteps: 500 },
    });
    expect(moved.value).toBe('limit');
  });

  test('a long text reaches the step cap', () => {
    const cells: Record<string, MemoryCell> = { ...GRID, K1: '1-'.repeat(5000) };
    for (const text of ['DAY(K1)', 'DATEVALUE(K1)', 'TIMEVALUE(K1)', 'DATEDIF(1,2,K1)'])
      expect(
        calc(text, { calendar: STRICT_1900, cells, limits: { maxRunSteps: 2000 } }).value
      ).toBe('limit');
    expect(calc('DAY(K1)', { calendar: STRICT_1900, cells }).value).toBe('text-conversion');
  });

  test('the work does not grow with the distance between dates or the offset', () => {
    const near = calc('NETWORKDAYS(1,10)').steps;
    const far = calc('NETWORKDAYS(1,2958465)').steps;
    expect(far).toBe(near);
    expect(calc('WORKDAY(1,2000000)').steps).toBeLessThan(calc('WORKDAY(1,10)').steps + 5);
    expect(calc('EDATE(1,119999)').steps).toBe(calc('EDATE(1,1)').steps);
  });
});
