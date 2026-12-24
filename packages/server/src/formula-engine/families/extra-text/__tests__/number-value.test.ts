/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// NUMBERVALUE of the extra text family. The expected values are the readings that the family
// states (`number-value.ts`): no subclause of ECMA-376 defines this name, and 18.17.2.6 leaves
// the conversion of text to a number to the implementation. The locale below is a test locale
// that the caller gives, not a claim about a region.
import { describe, expect, test } from 'bun:test';
import type { TextLocale } from '../index';
import { evalX, run, value } from './extra-eval';

const NOT = 'function-not-calculated NUMBERVALUE';

/** A locale with "," as the radix point and "." between thousands. */
const COMMA: TextLocale = {
  decimal: ',',
  group: '.',
  currency: '€',
  currencyAfter: true,
  currencySpace: true,
  negative: 'minus-first',
};

/** A locale with U+0020 between thousands. */
const SPACE: TextLocale = { ...COMMA, group: ' ' };

/** The value of NUMBERVALUE formula text with a locale. */
const local = (text: string, locale: TextLocale) => evalX(text, { options: { locale } }).value;

describe('NUMBERVALUE', () => {
  test('reads signed digits, spaces and percent signs in every locale', () => {
    expect(value('NUMBERVALUE("123")')).toBe('123');
    expect(value('_xlfn.NUMBERVALUE("-42")')).toBe('-42');
    expect(value('NUMBERVALUE("+7")')).toBe('7');
    expect(value('NUMBERVALUE(" 1 2 3 ")')).toBe('123');
    expect(value('NUMBERVALUE("50%")')).toBe('0.5');
    expect(value('NUMBERVALUE("5%%")')).toBe('0.0005');
    expect(value('NUMBERVALUE("-0")')).toBe('0');
    expect(value('NUMBERVALUE(12)')).toBe('12');
  });

  test('reads the separators that the call gives', () => {
    expect(value('NUMBERVALUE("1.5",".",",")')).toBe('1.5');
    expect(value('NUMBERVALUE("1,234.5",".",",")')).toBe('1234.5');
    expect(value('NUMBERVALUE("1.234.567,25",",",".")')).toBe('1234567.25');
    expect(value('NUMBERVALUE("12,5%",",",".")')).toBe('0.125');
    expect(value('NUMBERVALUE(",5",",",".")')).toBe('0.5');
    expect(value('NUMBERVALUE("-1 234,5",",",".")')).toBe('-1234.5');
    expect(value('NUMBERVALUE("0.1",".",",")')).toBe('0.1');
    // The exact decimal is read once: 1.1% is the double nearest 0.011.
    expect(value('NUMBERVALUE("1.1%",".",",")')).toBe('0.011');
  });

  test('uses the locale for each separator that the call does not give', () => {
    expect(local('NUMBERVALUE("1.234,5")', COMMA)).toBe('1234.5');
    expect(local('NUMBERVALUE("1,5",",")', COMMA)).toBe('1.5');
    expect(local('NUMBERVALUE("1 234,5")', SPACE)).toBe('1234.5');
    expect(local('NUMBERVALUE("1.5",".",",")', COMMA)).toBe('1.5');
  });

  test('text with a separator and no locale for it gives text-locale', () => {
    expect(value('NUMBERVALUE("1.5")')).toBe('text-locale');
    expect(value('NUMBERVALUE("1,5",",")')).toBe('text-locale');
    expect(value('NUMBERVALUE("1e3")')).toBe('text-locale');
  });

  test('text of ASCII letters only is #VALUE!', () => {
    expect(value('NUMBERVALUE("abc")')).toBe('#VALUE!');
    expect(value('NUMBERVALUE(" a b ")')).toBe('#VALUE!');
  });

  test('forms and separators without a verified reading are not calculated', () => {
    expect(value('NUMBERVALUE("")')).toBe(NOT);
    expect(value('NUMBERVALUE("   ")')).toBe(NOT);
    expect(value('NUMBERVALUE("1,23.5",".",",")')).toBe(NOT);
    expect(value('NUMBERVALUE("1234,567.5",".",",")')).toBe(NOT);
    expect(value('NUMBERVALUE("1.5.5",".",",")')).toBe(NOT);
    expect(value('NUMBERVALUE("1.",".",",")')).toBe(NOT);
    expect(value('NUMBERVALUE("1.5,0",".",",")')).toBe(NOT);
    expect(value('NUMBERVALUE("%5",".",",")')).toBe(NOT);
    expect(value('NUMBERVALUE("1e3",".",",")')).toBe(NOT);
    expect(value('NUMBERVALUE("(5)",".",",")')).toBe(NOT);
    expect(value('NUMBERVALUE("1.5","..",",")')).toBe(NOT);
    expect(value('NUMBERVALUE("1.5","",",")')).toBe(NOT);
    expect(value('NUMBERVALUE("1.5",".",".")')).toBe(NOT);
    expect(value('NUMBERVALUE("1.5","1",",")')).toBe(NOT);
    expect(value('NUMBERVALUE("1.5",".",)').startsWith('function-not-calculated')).toBe(true);
    expect(value('NUMBERVALUE({"1","2"})')).toBe(NOT);
    expect(value(`NUMBERVALUE("1${run('0', 400)}")`)).toBe(NOT);
    expect(value('NUMBERVALUE("1\u00A0000",".",",")')).toBe(NOT);
  });

  test('stops: an unsupported argument first, then the leftmost error, then conversions', () => {
    expect(value('NUMBERVALUE(#N/A,{".",","})')).toBe(NOT);
    expect(value('NUMBERVALUE(#N/A,#REF!)')).toBe('#N/A');
    expect(value('NUMBERVALUE(1.5)')).toBe('text-conversion');
    expect(value('NUMBERVALUE(TRUE)')).toBe('text-conversion');
    expect(value('NUMBERVALUE("1",TRUE)')).toBe('text-conversion');
  });

  test('each code unit of the text counts before it is read', () => {
    const cells = { A1: run('1', 3000) };
    expect(evalX('NUMBERVALUE(A1)', { cells, limits: { maxRunSteps: 5000 } }).value).toBe('limit');
    expect(evalX('NUMBERVALUE(A1)', { cells }).value).toBe(NOT);
  });
});
