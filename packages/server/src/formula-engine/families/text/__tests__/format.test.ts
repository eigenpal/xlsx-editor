/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// TEXT (ECMA-376 Part 1, 18.17.7.322) with the number format codes of 18.8.31, the date systems
// of 18.17.4.1, and the locale of the caller.
import { describe, expect, test } from 'bun:test';
import type { TextLocale } from '../index';
import { DOT, bare, evalText, value } from './text-eval';

const cases = (rows: readonly (readonly [string, string])[]) => {
  for (const [formula, want] of rows) expect([formula, value(formula)]).toEqual([formula, want]);
};

const COMMA: TextLocale = { ...DOT, decimal: ',', group: '.' };

describe('the examples of 18.17.7.322 and the probe cells', () => {
  test('numbers, percentages and a date in the 1900 date system', () => {
    cases([
      ['TEXT(1234.567,"$0.00")', '"$1234.57"'],
      // The example gives 12.5%. 18.8.31 displays "$" in each section, and that text decides.
      ['TEXT(.125,"$0.0%")', '"$12.5%"'],
      ['TEXT(1234.567,"YYYY-MM-DD HH:MM:SS")', '"1903-05-18 13:36:29"'],
    ]);
  });

  test('the probe cells and common formats', () => {
    cases([
      ['TEXT(1234.5,"0.00")', '"1234.50"'],
      ['TEXT(Z1,"0.00")', '"0.00"'],
      ['TEXT(Z2,"0.00")', '"1.00"'],
      ['TEXT(Z3,"0.00")', '"2.00"'],
      ['TEXT(Z4,"0.00")', '"x"'],
      ['TEXT(Z5,"0.00")', '#N/A'],
      ['TEXT(Y1:Y3,"0.00")', '"2.00"'],
      ['TEXT(1234.5,Z5)', '#N/A'],
      ['TEXT(0.5,"0%")', '"50%"'],
      ['TEXT(-1,"0;(0)")', '"(1)"'],
      ['TEXT(1234.5,"#,##0")', '"1,235"'],
      ['TEXT("abc","@")', '"abc"'],
      ['TEXT(0.75,"h:mm")', '"18:00"'],
      ['TEXT(1234.5,"0.0E+00")', '"1.2E+03"'],
      ['TEXT("12","0.0")', '"12.0"'],
    ]);
  });
});

describe('number codes of 18.8.31', () => {
  test('digit placeholders, the decimal point and the thousands separator', () => {
    cases([
      ['TEXT(5,"000")', '"005"'],
      ['TEXT(0,"#")', '""'],
      ['TEXT(0,"#.##")', '"."'],
      ['TEXT(1.5,"#.##")', '"1.5"'],
      ['TEXT(0.5,"#.00")', '".50"'],
      ['TEXT(1234567.891,"#,##0.00")', '"1,234,567.89"'],
      ['TEXT(12,"#,###")', '"12"'],
      ['TEXT(1234.5,"0.")', '"1235."'],
      ['TEXT(2.5,"0")', '"3"'],
      ['TEXT(-2.5,"0")', '"-3"'],
      ['TEXT(1E+15,"0")', '"1000000000000000"'],
    ]);
  });

  test('scaling by a trailing comma and by a percent sign', () => {
    cases([
      ['TEXT(1234567,"0,")', '"1235"'],
      ['TEXT(1234567,"0.0,,")', '"1.2"'],
      ['TEXT(1234567,"#,##0,")', '"1,235"'],
      ['TEXT(0.0123,"0.0%%")', '"123.0%%"'],
    ]);
  });

  test('scientific codes with one integer digit', () => {
    cases([
      ['TEXT(0.000123,"0.00E+00")', '"1.23E-04"'],
      ['TEXT(123,"0E+0")', '"1E+2"'],
      ['TEXT(123,"0.0e-00")', '"1.2e02"'],
      ['TEXT(0.000123,"0.0E-0")', '"1.2E-4"'],
      ['TEXT(9.96,"0.0E+00")', '"1.0E+01"'],
      ['TEXT(0,"0.0E+00")', '"0.0E+00"'],
      ['TEXT(-1234.5,"0.0E+00")', '"-1.2E+03"'],
      ['TEXT(1E+300,"0.0E+000")', '"1.0E+300"'],
    ]);
  });

  test('sections for positive, negative, zero and text values', () => {
    cases([
      ['TEXT(-5,"0;0")', '"5"'],
      ['TEXT(0,"0;(0);""zero""")', '"zero"'],
      ['TEXT(0,"0;(0)")', '"0"'],
      ['TEXT(-5,"0;(0);""zero""")', '"(5)"'],
      ['TEXT("ab","0;0;0;""[""@""]""")', '"[ab]"'],
      ['TEXT("ab","0;0;0")', '"ab"'],
      ['TEXT("ab","""<""@")', '"<ab"'],
      ['TEXT(3,"0;0;0;@")', '"3"'],
      ['TEXT("ab","""@""")', '"ab"'],
      ['TEXT("ab","0;@")', 'function-not-calculated TEXT'],
      ['TEXT("ab","@;0;0")', 'function-not-calculated TEXT'],
      ['TEXT("ab","?")', 'function-not-calculated TEXT'],
      ['TEXT(-1,"0;@")', 'function-not-calculated TEXT'],
    ]);
  });

  test('literals: quotes, a backslash, and the characters of 18.8.31', () => {
    cases([
      ['TEXT(5,"""n=""0")', '"n=5"'],
      ['TEXT(5,"\\#0")', '"#5"'],
      ['TEXT(5,"(0)")', '"(5)"'],
      ['TEXT(5,"0 ""kg""")', '"5 kg"'],
      ['TEXT(5,"+0-")', '"+5-"'],
      ['TEXT(5,"\\x0")', '"x5"'],
      ['TEXT(5,"""K""")', '"K"'],
      ['TEXT(5,"0 /")', '"5 /"'],
      ['TEXT(5,"/0")', 'function-not-calculated TEXT'],
    ]);
  });

  test('the separators of the locale of the caller', () => {
    const comma = (f: string) => evalText(f, { options: { locale: COMMA } }).value;
    expect(comma('TEXT(1234.5,"#,##0.00")')).toBe('"1.234,50"');
    expect(comma('TEXT(1234.5,"0.0E+00")')).toBe('"1,2E+03"');
    expect(bare('TEXT(1234.5,"0.00")')).toBe('text-locale');
    expect(bare('TEXT(1234.5,"#,##0")')).toBe('text-locale');
    expect(bare('TEXT(1234.5,"0")')).toBe('"1235"');
    expect(bare('TEXT(0.5,"0%")')).toBe('"50%"');
    expect(bare('TEXT("abc","@")')).toBe('"abc"');
  });
});

describe('date and time codes of 18.8.31', () => {
  test('dates in each date system of 18.17.4.1', () => {
    cases([
      ['TEXT(61,"yyyy-mm-dd")', '"1900-03-01"'],
      ['TEXT(2958465,"yyyy-mm-dd")', '"9999-12-31"'],
      ['TEXT(45000,"d/m/yy")', '"15/3/23"'],
      ['TEXT(45000,"dd"".""mm\\.yyyy")', '"15.03.2023"'],
      // "." and "," are not in the list of 18.8.31 of characters shown without quotes.
      ['TEXT(45000,"dd.mm.yyyy")', 'function-not-calculated TEXT'],
    ]);
    const in1904 = (f: string) => evalText(f, { options: { dateSystem: '1904' } }).value;
    expect(in1904('TEXT(0,"yyyy-mm-dd")')).toBe('"1904-01-01"');
    expect(in1904('TEXT(1,"yyyy-mm-dd")')).toBe('"1904-01-02"');
    expect(in1904('TEXT(2957003,"yyyy-mm-dd")')).toBe('"9999-12-31"');
    expect(in1904('TEXT(2957004,"yyyy-mm-dd")')).toBe('function-not-calculated TEXT');
  });

  test('minutes after an hour or before a second', () => {
    cases([
      ['TEXT(0.5+1/1440,"h:m")', '"12:1"'],
      ['TEXT(1/86400*75,"mm:ss")', '"01:15"'],
      ['TEXT(45000.75,"m/d h:mm")', '"3/15 18:00"'],
    ]);
  });

  test('shown seconds round and carry; other parts do not', () => {
    cases([
      // 12:00:00.4, 12:00:00.5 and 12:00:00.9997.
      ['TEXT(0.5+0.4/86400,"hh:mm:ss")', '"12:00:00"'],
      ['TEXT(0.5+0.5/86400,"hh:mm:ss")', '"12:00:01"'],
      ['TEXT(0.5+0.9997/86400,"hh:mm:ss")', '"12:00:01"'],
      ['TEXT(0.5+59.6/86400,"h:mm:ss")', '"12:01:00"'],
      ['TEXT(0.5+59.6/86400,"h:mm")', '"12:00"'],
      ['TEXT(0.999999,"h:mm:ss")', '"0:00:00"'],
      ['TEXT(0.999999,"h:mm")', '"23:59"'],
      ['TEXT(45000.999999,"mm:ss")', '"00:00"'],
      ['TEXT(45000.999999,"yyyy-mm-dd")', '"2023-03-15"'],
      ['TEXT(45000.99999,"yyyy-mm-dd hh:mm:ss")', '"2023-03-15 23:59:59"'],
      // The rounded time is the next day, and the section shows the date.
      ['TEXT(45000.999999,"yyyy-mm-dd hh:mm:ss")', 'function-not-calculated TEXT'],
      ['TEXT(2958465.999999,"d h:mm:ss")', 'function-not-calculated TEXT'],
    ]);
  });

  test('values and codes without a record', () => {
    cases([
      ['TEXT(60,"yyyy-mm-dd")', 'function-not-calculated TEXT'],
      ['TEXT(2958466,"yyyy")', 'function-not-calculated TEXT'],
      ['TEXT(-1,"h:mm")', 'function-not-calculated TEXT'],
      ['TEXT(45000,"mmm")', 'function-not-calculated TEXT'],
      ['TEXT(45000,"dddd")', 'function-not-calculated TEXT'],
      ['TEXT(0.5,"h AM/PM")', 'function-not-calculated TEXT'],
      ['TEXT(0.5,"[h]:mm")', 'function-not-calculated TEXT'],
      ['TEXT(0.5,"ss.00")', 'function-not-calculated TEXT'],
      ['TEXT(45000,"yyyyy")', 'function-not-calculated TEXT'],
      ['TEXT(1E+300,"h:mm")', 'function-not-calculated TEXT'],
    ]);
    expect(bare('TEXT(45000,"yyyy")')).toBe('function-not-calculated TEXT');
    expect(bare('TEXT(0.75,"h:mm")')).toBe('"18:00"');
  });
});

describe('a text value (18.17.7.322, 18.17.4, 18.8.31)', () => {
  const inComma = (f: string) =>
    evalText(f, { options: { locale: COMMA, dateSystem: '1900' } }).value;
  const noLocale = (f: string) => evalText(f, { options: { dateSystem: '1900' } }).value;

  test('a number in the locale of the caller', () => {
    cases([
      ['TEXT("12.5","0")', '"13"'],
      ['TEXT("1234.5","0")', '"1235"'],
      ['TEXT("1,234.5","0.00")', '"1234.50"'],
      ['TEXT("12.5","0%")', '"1250%"'],
      ['TEXT("50%","0.0")', '"0.5"'],
      ['TEXT(" 12 ","000")', '"012"'],
      ['TEXT("$1,000","0")', '"1000"'],
      ['TEXT("(5)","0;""minus ""0")', '"minus 5"'],
      ['TEXT("-5","0;(0)")', '"(5)"'],
      ['TEXT("1e3","0")', '"1000"'],
      ['TEXT("1e999","0")', '#NUM!'],
      ['TEXT("1"&REPT("0",400),"0")', '#NUM!'],
    ]);
    expect(inComma('TEXT("12,5","0.00")')).toBe('"12,50"');
    expect(inComma('TEXT("1.234,5","0")')).toBe('"1235"');
    expect(inComma('TEXT("1234.5","0")')).toBe('text-locale');
  });

  test('a date or a time of a lexical form of 18.17.4, with or without a locale', () => {
    for (const read of [value, noLocale]) {
      expect(read('TEXT("2024-02-29","yyyy")')).toBe('"2024"');
      expect(read('TEXT("2024-02-29T18:30","d/m/yy h:mm")')).toBe('"29/2/24 18:30"');
      expect(read('TEXT(" 2024-02-29 ","0")')).toBe('"45351"');
      expect(read('TEXT("06:00","h:mm")')).toBe('"6:00"');
      expect(read('TEXT("1900-03-01","0")')).toBe('"61"');
      // No such day or time, and a day of early 1900 whose serial two texts state differently.
      for (const text of ['2023-02-29', '24:00', '1900-02-28', '0001-01-01'])
        expect(read(`TEXT("${text}","0")`)).toBe('function-not-calculated TEXT');
    }
    const in1904 = (f: string) => evalText(f, { options: { dateSystem: '1904' } }).value;
    expect(in1904('TEXT("1904-01-02","0")')).toBe('"1"');
    expect(bare('TEXT("06:00","h:mm")')).toBe('"6:00"');
    expect(bare('TEXT("2024-02-29","yyyy")')).toBe('function-not-calculated TEXT');
  });

  test('a text without a digit is itself or takes the text section', () => {
    for (const read of [value, noLocale]) {
      expect(read('TEXT("abc","0")')).toBe('"abc"');
      expect(read('TEXT("","0")')).toBe('""');
      expect(read('TEXT("a-b","0;0;0;""<""@")')).toBe('"<a-b"');
    }
  });

  test('a text that can be a number or a date is refused, never returned', () => {
    const texts = ['3/4/2024', 'Mar 5', '10:53 pm', 'A-100', '1,23', '--5', '½', '１２', '€5'];
    for (const text of texts) {
      expect([text, value(`TEXT("${text}","0")`)]).toEqual([text, 'text-locale']);
      expect([text, noLocale(`TEXT("${text}","0")`)]).toEqual([text, 'text-conversion']);
      expect([text, noLocale(`TEXT("${text}","@")`)]).toEqual([text, 'text-conversion']);
    }
    for (const text of ['12.5', '1,234', '50%'])
      expect([text, noLocale(`TEXT("${text}","0")`)]).toEqual([text, 'text-conversion']);
    expect(noLocale('TEXT(" 12 ","000")')).toBe('"012"');
  });

  test('a long result is refused (18.17.2.6)', () => {
    const cells = { A1: 'q'.repeat(32767) };
    const run = (f: string) => evalText(f, { cells }).value;
    expect(run('LEN(TEXT(A1,"@"))')).toBe('32767');
    expect(run('TEXT(A1,"@!")')).toBe('function-not-calculated TEXT');
  });
});

describe('codes outside the subset', () => {
  test('each gives function-not-calculated', () => {
    cases([
      ['TEXT(1,"?")', 'function-not-calculated TEXT'],
      // 18.8.31 asks for quotes or a backslash around these characters.
      ['TEXT(1234.5,"2")', 'function-not-calculated TEXT'],
      ['TEXT(1234.5,"x")', 'function-not-calculated TEXT'],
      ['TEXT(5,"x0")', 'function-not-calculated TEXT'],
      // No code at all, in the format or in the selected section.
      ['TEXT(1,"")', 'function-not-calculated TEXT'],
      ['TEXT(1234.5,Z1)', 'function-not-calculated TEXT'],
      ['TEXT(-1,"0;")', 'function-not-calculated TEXT'],
      ['TEXT(1.5,"# ?/?")', 'function-not-calculated TEXT'],
      ['TEXT(1,"_)0")', 'function-not-calculated TEXT'],
      ['TEXT(1,"*-0")', 'function-not-calculated TEXT'],
      ['TEXT(1,"[Red]0")', 'function-not-calculated TEXT'],
      ['TEXT(1,"0;[Red]0")', '"1"'],
      // A condition of another section can select that section.
      ['TEXT(5,"0;[>3]0.00")', 'function-not-calculated TEXT'],
      ['TEXT(5,"0;""[>3]""0")', '"5"'],
      ['TEXT(1,"General")', 'function-not-calculated TEXT'],
      ['TEXT(1,"0;0;0;0;0")', 'function-not-calculated TEXT'],
      ['TEXT(1,"""open")', 'function-not-calculated TEXT'],
      ['TEXT(1,"0\\")', 'function-not-calculated TEXT'],
      ['TEXT(1,"0x0")', 'function-not-calculated TEXT'],
      ['TEXT(1,"00.0E+0")', 'function-not-calculated TEXT'],
      ['TEXT(1,"0.0E+#")', 'function-not-calculated TEXT'],
      ['TEXT(1,"0 h")', 'function-not-calculated TEXT'],
      ['TEXT(1,"0.0000000000000000000000000000000")', 'function-not-calculated TEXT'],
      ['TEXT(1E+16,"0")', 'function-not-calculated TEXT'],
      ['TEXT(-0.4,"0")', 'function-not-calculated TEXT'],
      [
        'TEXT(1,"%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%0")',
        'function-not-calculated TEXT',
      ],
    ]);
  });

  test('a logical format has no text (design D3)', () => {
    expect(value('TEXT(1234.5,Z2)')).toBe('text-conversion');
    expect(value('TEXT(1234.5,1.5)')).toBe('text-conversion');
  });

  test('a long format or value reaches the step cap', () => {
    const cells = { A1: `${'0'.repeat(3000)}`, B1: 'q'.repeat(3000) };
    const run = (f: string, steps: number) =>
      evalText(f, { cells, options: { locale: DOT }, limits: { maxRunSteps: steps } }).value;
    expect(run('TEXT(1,A1)', 2000)).toBe('limit');
    expect(run('LEN(TEXT(1,A1))', 20_000)).toBe('3000');
    expect(run('TEXT(B1,"@")', 2000)).toBe('limit');
    expect(run('LEN(TEXT(B1,"@"))', 20_000)).toBe('3000');
  });
});
