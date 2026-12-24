/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The bond family through the engine: the examples of ECMA-376 Part 1, 18.17.7, the two date
// systems of 18.17.4.1, the errors of each subclause, the optional arguments, the refused modes,
// and the work of a call. Each date is its serial day: 39493 is 2008-02-15 in the 1900 date
// system, and the same day is 38031 in the 1904 date system (1462 days less).
import { describe, expect, test } from 'bun:test';
import { entries } from '../index';
import { evaluate, number, value } from './eval';

/** The days between the 1900 and the 1904 serial day of one date (18.17.4.1). */
const SHIFT = 1462;

/** Each date argument of a formula with its 1904 serial day. */
const in1904 = (text: string, dates: readonly number[]) =>
  dates.reduce((out, day) => out.replaceAll(String(day), String(day - SHIFT)), text);

describe('examples of the standard', () => {
  // [formula with 1900 serial days, its date arguments, the printed result, its decimals]
  const EXAMPLES: readonly [string, readonly number[], number, number][] = [
    ['ACCRINT(38777,38961,38838,0.1,1100,2,0)', [38777, 38961, 38838], 18.33, 2],
    ['ACCRINT(38777,38961,38838,0.1,,2,0)', [38777, 38961, 38838], 16.67, 2],
    ['ACCRINTM(38777,38838,0.1,1100,0)', [38777, 38838], 18.33333333, 8],
    ['ACCRINTM(38777,38838,0.1,,0)', [38777, 38838], 16.66666667, 8],
    ['ACCRINTM(38777,38838,0.1,)', [38777, 38838], 16.66666667, 8],
    ['COUPDAYBS(39107,39767,2,1)', [39107, 39767], 71, 9],
    ['COUPDAYBS(39107,39767,2)', [39107, 39767], 70, 9],
    ['COUPDAYS(39107,39767,2,1)', [39107, 39767], 181, 9],
    ['COUPDAYS(39107,39767,2)', [39107, 39767], 180, 9],
    ['COUPDAYSNC(39107,39767,2,1)', [39107, 39767], 110, 9],
    ['COUPDAYSNC(39107,39767,2)', [39107, 39767], 110, 9],
    ['COUPNUM(39107,39767,2,1)', [39107, 39767], 4, 9],
    ['DISC(39107,39248,97.975,100,1)', [39107, 39248], 0.05242, 6],
    ['DURATION(39448,42370,0.08,0.09,2,1)', [39448, 42370], 5.993774956, 9],
    ['INTRATE(39493,39583,1000000,1014420,2)', [39493, 39583], 0.05768, 6],
    ['MDURATION(39448,42370,0.08,0.09,2,1)', [39448, 42370], 5.7357, 4],
    [
      'ODDFPRICE(39763,44256,39736,39873,0.0785,0.0625,100,2,1)',
      [39763, 44256, 39736, 39873],
      113.5977,
      4,
    ],
    [
      'ODDFYIELD(39763,44256,39736,39873,0.0575,84.5,100,2,0)',
      [39763, 44256, 39736, 39873],
      0.077246,
      6,
    ],
    ['PRICE(39493,43054,0.0575,0.065,100,2,0)', [39493, 43054], 94.6344, 4],
    ['PRICEDISC(39494,39508,0.0525,100,2)', [39494, 39508], 99.7958, 4],
    ['PRICEMAT(39493,39551,39397,0.061,0.061,0)', [39493, 39551, 39397], 99.9845, 4],
    ['RECEIVED(39493,39583,1000000,0.0575,2)', [39493, 39583], 1014584.65, 2],
    ['TBILLEQ(39538,39600,0.0914)', [39538, 39600], 0.094151, 6],
    ['TBILLPRICE(39538,39600,0.09)', [39538, 39600], 98.45, 4],
    ['TBILLYIELD(39538,39600,98.45)', [39538, 39600], 0.091417, 6],
    ['YIELD(39493,42689,0.0575,95.04287,100,2,0)', [39493, 42689], 0.065, 6],
    ['YIELDDISC(39494,39508,99.795,100,2)', [39494, 39508], 0.052823, 6],
    ['YIELDMAT(39522,39755,39394,0.0625,100.0123,0)', [39522, 39755, 39394], 0.060954, 6],
  ];

  test('each example gives its printed result in the 1900 date system', () => {
    for (const [text, , printed, decimals] of EXAMPLES) {
      const got = number(text);
      expect({ text, near: Math.abs(got - printed) < 0.5 * 10 ** -decimals }).toEqual({
        text,
        near: true,
      });
    }
  });

  test('the same dates in the 1904 date system give the same results', () => {
    for (const [text, dates] of EXAMPLES)
      expect([text, number(in1904(text, dates), { date1904: true })]).toEqual([text, number(text)]);
  });

  test('basis 3 has 365 days in each year', () => {
    expect(value('COUPDAYS(39107,39767,2,3)')).toBe('182.5');
    expect(value('COUPDAYS(39107,39767,4,3)')).toBe('91.25');
  });

  test('ACCRINT moves each day 31 to 30, also after 28 February (18.17.7.2, basis 0)', () => {
    // 2007-02-28 to 2007-03-31 is 30 days: 1000 x 0.1 / 2 x 30 / 180.
    expect(number('ACCRINT(39141,39325,39172,0.1,1000,2,0)')).toBeCloseTo((50 * 30) / 180, 12);
  });

  test('a coupon date is a serial day of the date system of the workbook', () => {
    // 2007-05-15 and 2006-11-15 (18.17.7.60, 18.17.7.62).
    expect(value('COUPNCD(39107,39767,2,1)')).toBe('39217');
    expect(value('COUPPCD(39107,39767,2,1)')).toBe('39036');
    expect(value('COUPNCD(37645,38305,2,1)', { date1904: true })).toBe('37755');
    expect(value('COUPPCD(37645,38305,2,1)', { date1904: true })).toBe('37574');
  });

  test('exact values that follow from the formulas of the subclauses', () => {
    // ACCRINTM: par x rate x A / D, with A = 60 and D = 360 by the 30/360 basis.
    expect(number('ACCRINTM(38777,38838,0.1,1100,0)')).toBeCloseTo((1100 * 0.1 * 60) / 360, 12);
    // TBILLPRICE: 100 x (1 - discount x DSM / 360), with DSM = 62.
    expect(number('TBILLPRICE(39538,39600,0.09)')).toBeCloseTo(100 * (1 - (0.09 * 62) / 360), 12);
    // TBILLYIELD: (100 - pr) / pr x 360 / DSM.
    expect(number('TBILLYIELD(39538,39600,98.45)')).toBeCloseTo(
      ((100 - 98.45) / 98.45) * (360 / 62),
      12
    );
    // MDURATION is DURATION / (1 + yld / frequency).
    expect(number('MDURATION(39448,42370,0.08,0.09,2,1)')).toBeCloseTo(
      number('DURATION(39448,42370,0.08,0.09,2,1)') / 1.045,
      12
    );
  });

  test('a yield function gives back the yield of its price function', () => {
    const p = value('PRICE(39493,43054,0.0575,0.065,100,2,0)');
    expect(number(`YIELD(39493,43054,0.0575,${p},100,2,0)`)).toBeCloseTo(0.065, 9);
    const q = value('ODDLPRICE(39485,39614,39370,0.0375,0.0405,100,2,0)');
    expect(number(`ODDLYIELD(39485,39614,39370,0.0375,${q},100,2,0)`)).toBeCloseTo(0.0405, 9);
    const r = value('ODDFPRICE(39763,44256,39736,39873,0.0785,0.0625,100,2,1)');
    expect(number(`ODDFYIELD(39763,44256,39736,39873,0.0785,${r},100,2,1)`)).toBeCloseTo(0.0625, 9);
  });
});

describe('date systems (18.17.4.1)', () => {
  test('serial day 0 is 1899-12-30 in the 1900 system and 1904-01-01 in the 1904 system', () => {
    // 366 is 1900-12-31, a month end: quarterly coupon dates fall on 1899-12-31 (1) and on
    // 1899-09-30 (-91).
    expect(value('COUPPCD(0,366,4)')).toBe('-91');
    expect(value('COUPNCD(0,366,4)')).toBe('1');
    // 366 is 1905-01-01 in the 1904 system: coupon dates fall on 1904-01-01 (0) and 1904-04-01.
    expect(value('COUPPCD(0,366,4)', { date1904: true })).toBe('0');
    expect(value('COUPNCD(0,366,4)', { date1904: true })).toBe('91');
  });

  test('the first and the last day of each system are dates, the days outside are #NUM!', () => {
    expect(value('TBILLPRICE(2958464,2958465,0.09)')).toBe('99.97500000000001');
    expect(value('TBILLPRICE(2958465,2958466,0.09)')).toBe('#NUM!');
    expect(value('TBILLPRICE(-693593,-693592,0.09)')).toBe('99.97500000000001');
    expect(value('TBILLPRICE(-693594,-693592,0.09)')).toBe('#NUM!');
    const in1904 = { date1904: true };
    expect(value('TBILLPRICE(2957002,2957003,0.09)', in1904)).toBe('99.97500000000001');
    expect(value('TBILLPRICE(2957003,2957004,0.09)', in1904)).toBe('#NUM!');
    expect(value('TBILLPRICE(-695055,-695054,0.09)', in1904)).toBe('99.97500000000001');
    expect(value('TBILLPRICE(-695056,-695054,0.09)', in1904)).toBe('#NUM!');
    // Settlement 9998-09-22 with maturity 9999-12-31: the coupon dates around it are 9997-12-31
    // and 9998-12-31.
    expect(value('COUPPCD(2958000,2958465,1)')).toBe('2957735');
    expect(value('COUPNCD(2958000,2958465,1)')).toBe('2958100');
  });

  test('the day of a serial value is its integer part (18.17.4.2)', () => {
    expect(value('DISC(38718.9,39078.99,90,100,2)')).toBe(value('DISC(38718,39078,90,100,2)'));
    expect(value('COUPNCD(39107.5,39767.75,2,1)')).toBe('39217');
  });

  test('the family of one date system is cached and differs from the other', () => {
    expect(entries()).toBe(entries({ date1904: false }));
    expect(entries({ date1904: true })).toBe(entries({ date1904: true }));
    expect(entries({ date1904: true })).not.toBe(entries());
  });
});

describe('errors of the subclauses', () => {
  test('#NUM! for each condition that a subclause states', () => {
    const NUM = [
      'PRICE(43054,39493,0.0575,0.065,100,2,0)',
      'PRICE(39493,43054,0.0575,0.065,100,3,0)',
      'PRICE(39493,43054,0.0575,0.065,100,2,5)',
      'PRICE(39493,43054,0.0575,0.065,100,2,-1)',
      'PRICE(39493,43054,-0.01,0.065,100,2,0)',
      'PRICE(39493,43054,0.0575,-0.01,100,2,0)',
      'PRICE(39493,43054,0.0575,0.065,0,2,0)',
      'ACCRINT(38718,38899,38808,0,1000,2,0)',
      'ACCRINT(38718,38899,38808,0.1,1000,2,5)',
      'ACCRINTM(39493,39493,0.1,1000,0)',
      'ACCRINTM(39493,39583,0.1,0,0)',
      'COUPDAYBS(39083,38777,1)',
      'COUPNUM(38777,39083,12)',
      'DISC(39107,39248,97.975,0,1)',
      'DISC(39107,39248,0,100,1)',
      'INTRATE(39493,39583,0,1014420,2)',
      'TBILLEQ(39538,39600,0)',
      'TBILLPRICE(39538,39600,0)',
      'TBILLYIELD(39538,39600,0)',
      // A Treasury bill matures within one year of settlement (18.17.7.319).
      'TBILLPRICE(39538,39904,0.09)',
      'YIELDMAT(39394,39755,39522,0.0625,100.0123,0)',
      'ODDLPRICE(39614,39485,39370,0.0375,0.0405,100,2,0)',
      'ODDFPRICE(39763,44256,39763,39873,0.0785,0.0625,100,2,1)',
    ];
    for (const text of NUM) expect([text, value(text)]).toEqual([text, '#NUM!']);
  });

  test('a bill matures within one year: the last day is a value', () => {
    expect(value('TBILLPRICE(39538,39903,0.09)')).toBe('90.875');
  });

  test('text that is not a number is #VALUE!, an error argument propagates in order', () => {
    expect(value('PRICE(Z4,43054,0.0575,0.065,100,2,0)')).toBe('#VALUE!');
    expect(value('PRICE(39493,43054,"x",Z5,100,2,0)')).toBe('#VALUE!');
    expect(value('PRICE(39493,43054,Z5,"x",100,2,0)')).toBe('#N/A');
    expect(value('PRICE(39493,43054,0.0575,0.065,100,2,Z5)')).toBe('#N/A');
  });

  test('number text and a logical value convert to numbers (18.17.2.4)', () => {
    expect(value('PRICE("39493",43054,0.0575,0.065,100,2,0)')).toBe(
      value('PRICE(39493,43054,0.0575,0.065,100,2,0)')
    );
    expect(value('COUPDAYBS(Z3,366,4)')).toBe(value('COUPDAYBS(2,366,4)'));
    expect(value('COUPDAYBS(Z2,366,4)')).toBe(value('COUPDAYBS(1,366,4)'));
  });
});

describe('optional arguments', () => {
  test('an omitted or an empty basis is 0, and an omitted par is 1000', () => {
    const base = value('PRICE(39493,43054,0.0575,0.065,100,2,0)');
    expect(value('PRICE(39493,43054,0.0575,0.065,100,2)')).toBe(base);
    expect(value('PRICE(39493,43054,0.0575,0.065,100,2,)')).toBe(base);
    expect(value('ACCRINTM(38777,38838,0.1)')).toBe(value('ACCRINTM(38777,38838,0.1,1000,0)'));
  });

  test('frequency and basis are truncated', () => {
    expect(value('PRICE(39493,43054,0.0575,0.065,100,2.9,0.9)')).toBe(
      value('PRICE(39493,43054,0.0575,0.065,100,2,0)')
    );
  });

  test('a reference of several cells in an optional argument is #VALUE!', () => {
    expect(value('PRICE(39493,43054,0.0575,0.065,100,2,Y1:Y3)')).toBe('#VALUE!');
    expect(value('ACCRINTM(38777,38838,0.1,Y1:Y3)')).toBe('#VALUE!');
  });

  test('an array in an optional argument gives its first element', () => {
    expect(value('PRICE(39493,43054,0.0575,0.065,100,2,{0,1})')).toBe(
      value('PRICE(39493,43054,0.0575,0.065,100,2,0)')
    );
    expect(value('PRICE(39493,43054,0.0575,0.065,100,2,{1,0})')).toBe(
      value('PRICE(39493,43054,0.0575,0.065,100,2,1)')
    );
  });

  test('a required argument outside its count is not calculated', () => {
    expect(value('PRICE(39493,43054,0.0575,0.065,100)')).toBe('function-not-calculated PRICE');
    expect(value('TBILLPRICE(39538,39600,0.09,0)')).toBe('function-not-calculated TBILLPRICE');
  });
});

describe('modes without evidence are not calculated', () => {
  test('AMORDEGRC and AMORLINC are not in the family', () => {
    expect(entries().has('AMORDEGRC')).toBe(false);
    expect(entries().has('AMORLINC')).toBe(false);
    expect(value('AMORLINC(2400,39679,39813,300,1,0.15,1)')).toBe(
      'function-not-calculated AMORLINC'
    );
    expect(value('AMORDEGRC(2400,39679,39813,300,1,0.15,1)')).toBe(
      'function-not-calculated AMORDEGRC'
    );
  });

  test('TBILLEQ for a bill of more than 182 days', () => {
    expect(value('TBILLEQ(39538,39720,0.09)')).toBe('0.09559979046621268');
    expect(value('TBILLEQ(39538,39721,0.09)')).toBe('function-not-calculated TBILLEQ');
  });

  test('ODDFPRICE and ODDFYIELD with a long first period', () => {
    expect(value('ODDFPRICE(39458,44256,39248,39873,0.0785,0.0625,100,2,1)')).toBe(
      'function-not-calculated ODDFPRICE'
    );
    expect(value('ODDFYIELD(39458,44256,39248,39873,0.0575,84.5,100,2,0)')).toBe(
      'function-not-calculated ODDFYIELD'
    );
  });

  test('actual/actual interest over a quasi-coupon period that holds a 29 February', () => {
    // 2006-06-15 to 2006-12-15 holds no 29 February: 1000 x 0.1 / 2 x 47 / 182.5.
    expect(number('ACCRINT(38883,39066,38930,0.1,1000,2,1)')).toBeCloseTo((50 * 47) / 182.5, 12);
    // 2007-12-15 to 2008-06-15 holds 2008-02-29.
    expect(value('ACCRINT(39248,39797,39508,0.1,1000,2,1)')).toBe(
      'function-not-calculated ACCRINT'
    );
    expect(value('ODDLPRICE(39763,44256,39736,0.0785,0.0625,100,2,1)')).toBe(
      'function-not-calculated ODDLPRICE'
    );
  });

  test('control: without the family no name of it is calculated', () => {
    for (const name of ['PRICE', 'YIELD', 'COUPNCD', 'TBILLPRICE', 'ODDFPRICE', 'ACCRINT'])
      expect(value(`${name}(39493,43054,0.0575,0.065,100,2,0)`, { family: false })).toBe(
        `function-not-calculated ${name}`
      );
  });
});

describe('the work of a call', () => {
  test('a price and a duration do not depend on the count of coupons', () => {
    // 2008-05-15 has 1 coupon left, 2028-02-15 has 40, and 9999-12-31 has more than 30000.
    for (const name of ['PRICE', 'DURATION']) {
      const tail = name === 'PRICE' ? '0.065,100,4,0' : '0.065,4,0';
      const [short, long, last] = [39583, 46798, 2958465].map(
        (maturity) => evaluate(`${name}(39493,${maturity},0.0575,${tail})`).steps
      );
      expect(long).toBe(short!);
      expect(last).toBe(short!);
    }
  });

  test('each Newton step of a yield charges one step', () => {
    const call = evaluate('PRICE(39493,42689,0.0575,0.065,100,2,0)').steps - 1;
    // The first step starts at a yield of zero. The fourth one settles.
    expect(evaluate('YIELD(39493,42689,0.0575,95.04287,100,2,0)').steps).toBe(call + 4);
    for (const price of [0.001, 1, 60, 99, 101, 300, 1e6])
      for (const maturity of [40224, 42689, 54058, 2958465]) {
        const text = `YIELD(39493,${maturity},0.0575,${price},100,2,0)`;
        expect([text, evaluate(text).steps <= call + 16]).toEqual([text, true]);
      }
  });

  test('supplied text charges its code units', () => {
    const plain = evaluate('PRICE(39493,43054,0.0575,0.065,100,2,0)').steps;
    expect(evaluate('PRICE("39493",43054,0.0575,0.065,100,2,0)').steps - plain).toBe(5);
  });

  test('the cap on steps stops a call, and a call within the cap completes', () => {
    const steps = evaluate('YIELD(39493,43054,0.0575,94.63436162132213,100,2,0)').steps;
    const limits = (maxRunSteps: number) => ({ limits: { maxRunSteps } });
    const text = 'YIELD(39493,43054,0.0575,94.63436162132213,100,2,0)';
    expect(value(text, limits(steps - 1))).toBe('limit');
    expect(number(text, limits(steps))).toBeCloseTo(0.065, 14);
    expect(value('ACCRINT(1,2958000,2957000,0.1,1000,4,0)', limits(1000))).toBe('limit');
  });
});
