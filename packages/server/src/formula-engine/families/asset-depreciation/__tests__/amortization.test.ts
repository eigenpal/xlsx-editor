/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// AMORLINC (ECMA-376 Part 1, 18.17.7.8) and AMORDEGRC (18.17.7.7) through the engine: the examples
// of the subclauses, independent schedules worked by hand, each basis, both date systems of
// 18.17.4.1, the #NUM! conditions, the open modes and the work of a call. Each date is its serial
// day: 39679 is 2008-08-19 and 39813 is 2008-12-31 in the 1900 system; the same days are 1462 less
// in the 1904 system.
import { describe, expect, test } from 'bun:test';
import { entries, MAX_DEGRESSIVE_PERIODS } from '../index';
import { evaluate, number, value } from './amortization-eval';

const SHIFT = 1462;
const linc = (period: number, basis = '1', dates = '39679,39813') =>
  `AMORLINC(2400,${dates},300,${period},0.15,${basis})`;
const degrc = (period: number, rate = '0.15', basis = '1') =>
  `AMORDEGRC(2400,39679,39813,300,${period},${rate},${basis})`;
const NOT = (name: string) => `function-not-calculated ${name}`;

describe('examples of the standard', () => {
  test('AMORLINC period 1 is 360.00 (18.17.7.8)', () => {
    expect(number(linc(1))).toBe(360);
  });

  test('AMORDEGRC period 1 is 776.00 (18.17.7.7)', () => {
    expect(number(degrc(1))).toBe(776);
  });

  test('the same examples with the 1904 serial days of the same dates', () => {
    const dates = `${39679 - SHIFT},${39813 - SHIFT}`;
    expect(number(linc(1, '1', dates), { date1904: true })).toBe(360);
    expect(
      number(`AMORDEGRC(2400,${dates},300,1,0.15,1)`, {
        date1904: true,
      })
    ).toBe(776);
  });
});

describe('independent schedules', () => {
  test('AMORLINC: the prorated first period, whole years, the crossing, then 0', () => {
    // 134 actual days of a year of 365 (the span holds no 29 February): 360 x 134 / 365.
    expect(number(linc(0))).toBeCloseTo((360 * 134) / 365, 12);
    for (const period of [1, 2, 3, 4, 5]) expect(number(linc(period))).toBe(360);
    // 132.16 + 5 x 360 = 1932.16, and one more year passes cost - salvage = 2100.
    const crossing = evaluate(linc(6));
    expect(crossing.value).toBe(NOT('AMORLINC'));
    expect(crossing.gaps).toEqual(['salvage']);
    expect(number(linc(7))).toBe(0);
    expect(number(linc(1e9))).toBe(0);
  });

  test('AMORLINC: each basis of the first period', () => {
    // 30/360 counts 131 days (31 December is day 30), actual/360 and actual/365 count 134.
    expect(number(linc(0, '0'))).toBeCloseTo(131, 12);
    expect(number(linc(0, ''))).toBeCloseTo(131, 12);
    expect(number('AMORLINC(2400,39679,39813,300,0,0.15)')).toBeCloseTo(131, 12);
    expect(number(linc(0, '2'))).toBeCloseTo(134, 12);
    expect(number(linc(0, '3'))).toBeCloseTo((360 * 134) / 365, 12);
    expect(number(linc(0, '4'))).toBeCloseTo(131, 12);
    // A truncated basis: 1.9 is 1.
    expect(number(linc(0, '1.9'))).toBeCloseTo((360 * 134) / 365, 12);
  });

  test('AMORLINC: a span that holds 29 February has a year of 366 days by actual/actual', () => {
    // 2008-02-01 (39479) to 2008-12-31: 334 days.
    expect(number(linc(0, '1', '39479,39813'))).toBeCloseTo((360 * 334) / 366, 12);
  });

  test('AMORLINC: a quantity schedule of actual/365 from 2020-07-01 to 2020-12-31', () => {
    // 10000 at 20 percent: 2000 a year. 183 days of 365 first, then whole years up to 9000.
    const at = (p: number) => `AMORLINC(10000,44013,44196,1000,${p},0.2,3)`;
    expect(number(at(0))).toBeCloseTo((2000 * 183) / 365, 10);
    expect([1, 2, 3].map((p) => number(at(p)))).toEqual([2000, 2000, 2000]);
    expect(value(at(4))).toBe(NOT('AMORLINC'));
    expect(number(at(5))).toBe(0);
  });

  test('AMORLINC: a schedule that ends on the limit exactly', () => {
    // No first period (purchase on its end), four years of 250 reach 1000. The next period
    // reads two ways at a cumulated value equal to the limit: open. After it, 0.
    const at = (p: number) => `AMORLINC(1000,44196,44196,0,${p},0.25,0)`;
    expect([0, 1, 2, 3, 4].map((p) => number(at(p)))).toEqual([0, 250, 250, 250, 250]);
    expect(value(at(5))).toBe(NOT('AMORLINC'));
    expect(number(at(6))).toBe(0);
  });

  test('AMORDEGRC: whole amounts on the book value that is left', () => {
    // Life 6.67 years: coefficient 2.5, rate 0.375. 900 x 134 / 365 = 330.41 rounds to 330.
    // Then 2070 x 0.375 = 776.25, 1294 x 0.375 = 485.25, 809 x 0.375 = 303.375.
    expect([0, 1, 2, 3].map((p) => number(degrc(p)))).toEqual([330, 776, 485, 303]);
    // Periods 4 to 7 can be the period before the last, or the last: open.
    for (const period of [4, 5, 6, 7]) {
      const r = evaluate(degrc(period));
      expect(r.value).toBe(NOT('AMORDEGRC'));
      expect(r.gaps).toEqual(['final-periods']);
    }
    expect(number(degrc(8))).toBe(0);
    expect(number(degrc(1e300))).toBe(0);
  });

  test('AMORDEGRC: the coefficient of each life', () => {
    // Life 3.33: 1.5, rate 0.45, 1080 x 134 / 365 = 396.49. Only period 0 is before the final ones.
    expect(number(degrc(0, '0.3'))).toBe(396);
    expect(value(degrc(1, '0.3'))).toBe(NOT('AMORDEGRC'));
    // Life 6 (Y1 is 1/6) is between 5 and 6: 2, rate 1/3. 800 x 134 / 365 = 293.70.
    expect(number(degrc(0, 'Y1'))).toBe(294);
    // Life 10: 2.5, rate 0.25. 600 x 134 / 365 = 220.27, then 2179 x 0.25 = 544.75.
    expect(number(degrc(0, '0.1'))).toBe(220);
    expect(number(degrc(1, '0.1'))).toBe(545);
    // Rate 0: an infinite life, and nothing to depreciate.
    expect(number(degrc(0, '0'))).toBe(0);
    expect(number(degrc(40, '0'))).toBe(0);
  });

  test('a salvage above the cost leaves nothing to depreciate', () => {
    expect(number('AMORLINC(100,39679,39813,200,0,0.15,1)')).toBe(0);
    expect(number('AMORDEGRC(100,39679,39813,200,1,0.15,1)')).toBe(0);
  });
});

describe('errors of the subclauses', () => {
  test.each(['AMORLINC', 'AMORDEGRC'])('%s: #NUM! for each condition', (name) => {
    const call = (args: string) => value(`${name}(${args})`);
    expect(call('-1,39679,39813,300,1,0.15,1')).toBe('#NUM!');
    expect(call('2400,39679,39813,-1,1,0.15,1')).toBe('#NUM!');
    expect(call('2400,39679,39813,300,-1,0.15,1')).toBe('#NUM!');
    expect(call('2400,39679,39813,300,1,-0.15,1')).toBe('#NUM!');
    expect(call('2400,39679,39813,300,1,0.15,5')).toBe('#NUM!');
    expect(call('2400,39679,39813,300,1,0.15,-1')).toBe('#NUM!');
    // The limits of the 1900 system: 0001-01-01 is -693593, 9999-12-31 is 2958465.
    expect(call('2400,-693594,39813,300,1,0.15,1')).toBe('#NUM!');
    expect(call('2400,39679,2958466,300,1,0.15,1')).toBe('#NUM!');
    // 2958465 is a date of the 1900 system, not of the 1904 system (last 2957003).
    expect(value(`${name}(2400,39679,2958465,300,1,0.15,1)`, { date1904: true })).toBe('#NUM!');
    // The first error of the arguments, in order, is the result.
    expect(call('Z5,39679,39813,300,1,0.15,1')).toBe('#N/A');
    expect(call('2400,"x",39813,300,1,0.15,1')).toBe('#VALUE!');
    // A text number converts as in a number context.
    expect(call('2400,39679,39813,300,Z3,0.15,1')).not.toBe('#VALUE!');
  });

  test('AMORDEGRC: #NUM! for each refused life, open at each boundary', () => {
    // Lives 2.5, 2, 1, 0.5 and 4.55.
    for (const rate of ['0.4', '0.5', '1', '2', '0.22'])
      expect(value(degrc(1, rate))).toBe('#NUM!');
    // Lives 3, 4 and 5 read as a coefficient by one range and #NUM! by the other.
    for (const rate of ['1/3', '0.25', '0.2']) {
      const r = evaluate(degrc(0, rate));
      expect(r.value).toBe(NOT('AMORDEGRC'));
      expect(r.gaps).toEqual(['life-boundary']);
    }
    // AMORLINC has no life condition.
    expect(number('AMORLINC(2400,39679,39813,300,1,0.5,1)')).toBe(1200);
  });
});

describe('open modes', () => {
  test.each(['AMORLINC', 'AMORDEGRC'])('%s: a period that is not whole', (name) => {
    const r = evaluate(`${name}(2400,39679,39813,300,1.5,0.15,1)`);
    expect(r.value).toBe(NOT(name));
    expect(r.gaps).toEqual(['partial-period']);
  });

  test.each(['AMORLINC', 'AMORDEGRC'])('%s: a first period out of order or past a year', (name) => {
    // First-period before the purchase, and 2008-01-01 to 2009-12-31.
    for (const dates of ['39813,39679', '39448,40178']) {
      const r = evaluate(`${name}(2400,${dates},300,1,0.15,1)`);
      expect(r.value).toBe(NOT(name));
      expect(r.gaps).toEqual(['first-period']);
    }
  });

  test('AMORDEGRC: an amount halfway between two units', () => {
    // 900 x 131 / 360 = 327.5 by 30/360.
    const r = evaluate(degrc(0, '0.15', '0'));
    expect(r.value).toBe(NOT('AMORDEGRC'));
    expect(r.gaps).toEqual(['half-unit']);
  });

  test('AMORDEGRC: a period past the step limit', () => {
    // Life 10000 years: each period of 1E9 x 0.00025 is far from 0.
    const r = evaluate('AMORDEGRC(1E9,39679,39813,0,1500,0.0001,1)');
    expect(r.value).toBe(NOT('AMORDEGRC'));
    expect(r.gaps).toEqual(['period-limit']);
    // One step for each period stepped, and a few for the call.
    expect(r.steps).toBeLessThan(MAX_DEGRESSIVE_PERIODS + 20);
  });
});

describe('work and determinism', () => {
  test('AMORLINC has a closed form: the period does not change the work', () => {
    const steps = evaluate(linc(1)).steps;
    expect(evaluate(linc(1e9)).steps).toBe(steps);
    expect(evaluate(linc(1e300)).steps).toBe(steps);
  });

  test('AMORDEGRC stops where an amount is 0', () => {
    // Life 100: rate 2.5 x 0.01 = 0.025. No first period, and 10 x 0.025 = 0.25 rounds to 0, so
    // every later period before the final ones (from 98) is 0. Period 90 takes 2 steps, not 91.
    const r = evaluate('AMORDEGRC(10,39813,39813,0,90,0.01,0)');
    expect(r.value).toBe('0');
    expect(r.steps).toBeLessThan(20);
    // Period 98 can be the period before the last: open.
    expect(value('AMORDEGRC(10,39813,39813,0,98,0.01,0)')).toBe(NOT('AMORDEGRC'));
  });

  test('a run step cap stops the call', () => {
    const r = evaluate('AMORDEGRC(1E9,39679,39813,0,900,0.0001,1)', {
      limits: { maxRunSteps: 100 },
    });
    expect(r.value).toBe('limit');
  });

  test('the same call gives the same value, and the entries are shared by date system', () => {
    expect(value(degrc(2))).toBe(value(degrc(2)));
    expect(entries()).toBe(entries({ date1904: false }));
    expect(entries({ date1904: true })).not.toBe(entries());
    expect([...entries().keys()]).toEqual(['AMORDEGRC', 'AMORLINC']);
  });

  test('without the family the names are not calculated', () => {
    expect(value(linc(1), { family: false })).toBe(NOT('AMORLINC'));
  });
});
