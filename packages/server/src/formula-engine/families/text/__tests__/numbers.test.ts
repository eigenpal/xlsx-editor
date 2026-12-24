/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The number text calls of the scalar text family: DOLLAR (ECMA-376 Part 1, 18.17.7.94), FIXED
// (18.17.7.124), USDOLLAR (18.17.7.336) and VALUE (18.17.7.337), with the locale of the caller.
import { describe, expect, test } from 'bun:test';
import type { TextLocale } from '../index';
import { bare, evalText, value } from './text-eval';

const cases = (rows: readonly (readonly [string, string])[], locale?: TextLocale) => {
  for (const [formula, want] of rows) {
    const got = locale ? evalText(formula, { options: { locale } }).value : value(formula);
    expect([formula, got]).toEqual([formula, want]);
  }
};

/** The four locales of the examples of 18.17.7.94. */
const PARENTHESES: TextLocale = {
  decimal: '.',
  group: ',',
  currency: '$',
  currencyAfter: false,
  currencySpace: false,
  negative: 'parentheses',
};
const AFTER: TextLocale = {
  decimal: ',',
  group: ' ',
  currency: '€',
  currencyAfter: true,
  currencySpace: true,
  negative: 'minus-first',
};
const FRANCS: TextLocale = {
  decimal: '.',
  group: "'",
  currency: 'SFr.',
  currencyAfter: false,
  currencySpace: true,
  negative: 'minus-after-currency',
};
const KRONOR: TextLocale = {
  ...AFTER,
  currency: 'kr',
  currencyAfter: false,
  negative: 'minus-after-currency',
};

describe('the examples of each subclause', () => {
  test('DOLLAR in each locale of 18.17.7.94', () => {
    const rows = (a: string, b: string, c: string) =>
      [
        ['DOLLAR(1234.567)', a],
        ['DOLLAR(1234.567,-2)', b],
        ['DOLLAR(-1234.567,4)', c],
      ] as const;
    cases(rows('"$1,234.57"', '"$1,200"', '"($1,234.5670)"'), PARENTHESES);
    cases(rows('"1 234,57 €"', '"1 200 €"', '"-1 234,5670 €"'), AFTER);
    cases(rows('"SFr. 1\'234.57"', '"SFr. 1\'200"', '"SFr. -1\'234.5670"'), FRANCS);
    cases(rows('"kr 1 234,57"', '"kr 1 200"', '"kr -1 234,5670"'), KRONOR);
  });

  test('FIXED and USDOLLAR', () => {
    cases([
      ['FIXED(1234567)', '"1,234,567.00"'],
      ['FIXED(1234567.555555,4,TRUE)', '"1234567.5556"'],
      ['FIXED(.555555,10)', '"0.5555550000"'],
      ['FIXED(1234567,-3)', '"1,235,000"'],
      ['USDOLLAR(1234.567)', '"$1,234.57"'],
      ['USDOLLAR(1234.567,-2)', '"$1,200"'],
      ['USDOLLAR(-1234.567,4)', '"($1,234.5670)"'],
    ]);
  });

  test('VALUE', () => {
    cases([
      ['VALUE("123.456")', '123.456'],
      ['VALUE("$1,000")', '1000'],
      // 0.188056 at six places, 16:48:00 less 12:17:12 = 4:30:48 = 16248 / 86400.
      ['ROUND(VALUE("16:48:00")-VALUE("12:17:12"),6)', '0.188056'],
      ['ROUND((VALUE("16:48:00")-VALUE("12:17:12"))*86400,6)', '16248'],
    ]);
  });
});

describe('the probe cells, the counts of places and the coercions', () => {
  test('DOLLAR', () => {
    cases([
      ['DOLLAR(1234.567,2)', '"$1,234.57"'],
      ['DOLLAR(1234.567,)', '"$1,235"'],
      ['DOLLAR(Z1,2)', '"$0.00"'],
      ['DOLLAR(Z2,2)', '"$1.00"'],
      ['DOLLAR(Z3,2)', '"$2.00"'],
      ['DOLLAR(Z4,2)', '#VALUE!'],
      ['DOLLAR(Z5,2)', '#N/A'],
      ['DOLLAR(Y1:Y3,2)', '"$2.00"'],
      ['DOLLAR(1234.567,Z1)', '"$1,235"'],
      ['DOLLAR(1234.567,Z2)', '"$1,234.6"'],
      ['DOLLAR(1234.567,Z3)', '"$1,234.57"'],
      ['DOLLAR(1234.567,Z4)', '#VALUE!'],
      ['DOLLAR(-1234.567,4)', '"-$1,234.5670"'],
      ['DOLLAR(0.5,0)', '"$1"'],
      ['DOLLAR(2.5,0)', '"$3"'],
      ['DOLLAR(1234.567,2.9)', '"$1,234.57"'],
    ]);
  });

  test('FIXED', () => {
    cases([
      ['FIXED(1234.567,1,FALSE)', '"1,234.6"'],
      ['FIXED(1234.567)', '"1,234.57"'],
      ['FIXED(1234.567,)', '"1,234.57"'],
      ['FIXED(1234.567,1,)', '"1,234.6"'],
      ['FIXED(Z1,1,FALSE)', '"0.0"'],
      ['FIXED(Z2,1,FALSE)', '"1.0"'],
      ['FIXED(Z4,1,FALSE)', '#VALUE!'],
      ['FIXED(1234.567,Z1,FALSE)', '"1,235"'],
      ['FIXED(1234.567,Y1:Y3,FALSE)', '"1,234.57"'],
      ['FIXED(1234.567,1,Z1)', '"1,234.6"'],
      ['FIXED(1234.567,1,Z2)', '"1234.6"'],
      ['FIXED(1234.567,1,Y1:Y3)', '"1234.6"'],
      ['FIXED(1234.567,-1)', '"1,230"'],
      ['FIXED(-1234.567,1,TRUE)', '"-1234.6"'],
      ['FIXED(0.5,0)', '"1"'],
      ['FIXED(1E+15,0)', '"1,000,000,000,000,000"'],
    ]);
  });

  test('VALUE', () => {
    cases([
      ['VALUE("123")', '123'],
      // Empty is 0 as a number and "" as a text: 18.17.7.337 does not select one.
      ['VALUE(Z1)', 'function-not-calculated VALUE'],
      ['VALUE(Z3)', '2'],
      ['VALUE(Z4)', '#VALUE!'],
      ['VALUE(Z5)', '#N/A'],
      ['VALUE(Y1:Y3)', '2'],
      ['VALUE("1.5")', '1.5'],
      ['VALUE("1e3")', '1000'],
      ['VALUE(" 12 ")', '12'],
      ['VALUE("abc")', '#VALUE!'],
      ['VALUE("50%")', '0.5'],
      ['VALUE("")', '#VALUE!'],
      ['VALUE("(5)")', '-5'],
      ['VALUE("12:00")', '0.5'],
    ]);
  });
});

describe('boundaries and refusals', () => {
  test('DOLLAR and VALUE need the locale of the caller', () => {
    expect(bare('DOLLAR(1)')).toBe('text-locale');
    expect(bare('DOLLAR(Z5)')).toBe('#N/A');
    expect(bare('VALUE("1.5")')).toBe('text-conversion');
    expect(bare('VALUE(" -12 ")')).toBe('-12');
    expect(bare('VALUE("abc")')).toBe('#VALUE!');
    expect(bare('FIXED(1.5)')).toBe('"1.50"');
    expect(bare('USDOLLAR(1.5)')).toBe('"$1.50"');
  });

  test('VALUE reads only the separators of its locale', () => {
    cases(
      [
        ['VALUE("1 234,5")', '1234.5'],
        ['VALUE("1 234,5 €")', '1234.5'],
        ['VALUE("1,234.5")', 'text-locale'],
        ['VALUE("-€1")', 'text-locale'],
      ],
      AFTER
    );
    cases([
      ['VALUE("1,23")', 'text-locale'],
      ['VALUE("12,345,678.5")', '12345678.5'],
      ['VALUE("1234,567")', 'text-locale'],
      ['VALUE("-$1,000.25")', '-1000.25'],
      ['VALUE("$-5")', '-5'],
      ['VALUE("+5")', '5'],
      ['VALUE("+$5")', '5'],
      ['VALUE("(-5)")', 'text-locale'],
      ['VALUE("1e")', 'text-locale'],
      ['VALUE(".5")', '0.5'],
      ['VALUE("5.")', '5'],
      ['VALUE("23-Mar-2002")', 'text-locale'],
      ['VALUE("24:00")', 'function-not-calculated VALUE'],
      ['VALUE("1:60")', 'text-locale'],
      ['VALUE(TRUE)', 'text-conversion'],
      ['VALUE(Z2)', 'text-conversion'],
      ['VALUE("1"&REPT("0",400))', '#NUM!'],
    ]);
  });

  test('VALUE reads one sign at most', () => {
    const texts = ['+-5', '++5', '--5', '-+5', '-$-5', '+$-5', '-$+5', '+$+5.5', '(+5)', '($-5)'];
    for (const text of texts)
      expect([text, value(`VALUE("${text}")`)]).toEqual([text, 'text-locale']);
    for (const text of ['+-5', '++5'])
      expect([text, bare(`VALUE("${text}")`)]).toEqual([text, 'text-conversion']);
  });

  test('FIXED does not write a symbol that the locale gives another role', () => {
    cases(
      [
        ['FIXED(1.234,3)', 'text-locale'],
        ['FIXED(1234,0)', 'text-locale'],
        ['FIXED(1234.5,1,TRUE)', 'text-locale'],
        // These results hold no separator, so both readings give them.
        ['FIXED(1234,0,TRUE)', '"1234"'],
        ['FIXED(-12.5,0)', '"-13"'],
        ['FIXED(Z5)', '#N/A'],
        // 18.17.7.336 states the symbols of USDOLLAR.
        ['USDOLLAR(1234.5)', '"$1,234.50"'],
      ],
      { ...AFTER, group: '.' }
    );
    // "." is the radix point here, and "'" groups.
    cases(
      [
        ['FIXED(123.5)', '"123.50"'],
        ['FIXED(1234.5,1,TRUE)', '"1234.5"'],
        ['FIXED(1234.5)', 'text-locale'],
      ],
      FRANCS
    );
    expect(value('VALUE(FIXED(1234.5,1))')).toBe('1234.5');
  });

  test('counts of decimal places that no text or record settles', () => {
    cases([
      ['FIXED(1,10)', '"1.0000000000"'],
      ['FIXED(1,11)', 'function-not-calculated FIXED'],
      ['FIXED(1,127)', 'function-not-calculated FIXED'],
      ['DOLLAR(1,11)', 'function-not-calculated DOLLAR'],
      ['DOLLAR(1,128)', 'function-not-calculated DOLLAR'],
      ['USDOLLAR(1,11)', 'function-not-calculated USDOLLAR'],
      ['USDOLLAR(1,128)', 'function-not-calculated USDOLLAR'],
      ['USDOLLAR(1,)', 'function-not-calculated USDOLLAR'],
      ['FIXED(1,-1E+300)', '"0"'],
      ['FIXED(1E+16,0)', 'function-not-calculated FIXED'],
      ['FIXED(-0.4,0)', '"0"'],
      ['DOLLAR(-0.004)', '"$0.00"'],
      ['FIXED(1,2,"x")', 'text-conversion'],
      ['FIXED(1,2,Z3)', 'text-conversion'],
    ]);
  });

  test('rounding at 15 significant digits, half away from zero', () => {
    cases([
      ['FIXED(2.675,2)', '"2.68"'],
      ['FIXED(-2.5,0)', '"-3"'],
      ['FIXED(1.005,2)', '"1.01"'],
      ['FIXED(999.995,2)', '"1,000.00"'],
      ['FIXED(0.1+0.2,16-6)', '"0.3000000000"'],
      ['USDOLLAR(-0.5,0)', '"($1)"'],
    ]);
  });

  test('the locale of the caller is checked once, when the entries are made', () => {
    const bad = (locale: Partial<TextLocale>) => () =>
      evalText('DOLLAR(1)', { options: { locale: { ...PARENTHESES, ...locale } } });
    expect(bad({ decimal: '' })).toThrow(TypeError);
    expect(bad({ decimal: '..' })).toThrow(TypeError);
    expect(bad({ group: '.' })).toThrow(TypeError);
    expect(bad({ currency: '1$' })).toThrow(TypeError);
    expect(bad({ currency: 'x'.repeat(9) })).toThrow(TypeError);
    expect(bad({ currencyAfter: true, negative: 'minus-after-currency' })).toThrow(TypeError);
  });

  test('a long text reaches the step cap of VALUE', () => {
    const cells = { A1: `${' '.repeat(5000)}1` };
    expect(evalText('VALUE(A1)', { cells, limits: { maxRunSteps: 4000 } }).value).toBe('limit');
    expect(evalText('VALUE(A1)', { cells, limits: { maxRunSteps: 20_000 } }).value).toBe('1');
  });
});
