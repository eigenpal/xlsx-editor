/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The values of design D3 (workbook-formulas task 3.1): the error values of ECMA-376 Part 1,
// 18.17.3, the text of a number (18.17.5.3), the conversions (18.17.2.6), and the comparisons
// (18.17.2.2), with the cases that the measured record decides.
import { describe, expect, test } from 'bun:test';
import {
  calculatedCell,
  calculatedRecord,
  type CalculatedCell,
} from '../../../../../scripts/fixtures/calculated.ts';
import {
  EMPTY,
  FORMULA_ERRORS,
  compareValues,
  errorValue,
  firstStop,
  isFormulaError,
  numberResult,
  numberText,
  toLogical,
  toNumber,
  toText,
  unsupported,
  type CalculatedValue,
  type ComparisonOperator,
  type OperandValue,
} from '../formula-values';

const num = (value: number): OperandValue => ({ kind: 'number', value });
const str = (text: string): OperandValue => ({ kind: 'string', text });
const bool = (value: boolean): OperandValue => ({ kind: 'boolean', value });

/** A calculated value as the measured record writes a cell. */
function asCell(value: CalculatedValue): CalculatedCell {
  switch (value.kind) {
    case 'number':
      return { t: 'n', v: numberText(value.value) };
    case 'string':
      return { t: 'str', v: value.text };
    case 'boolean':
      return { t: 'b', v: value.value ? '1' : '0' };
    case 'error':
      return { t: 'e', v: value.code };
  }
}

const record = calculatedRecord();
const measured = (sheet: string, ref: string) => calculatedCell(record, sheet, ref);

describe('error values (18.17.3)', () => {
  test('the eight error values, and no other', () => {
    expect(FORMULA_ERRORS).toEqual([
      '#DIV/0!',
      '#GETTING_DATA',
      '#N/A',
      '#NAME?',
      '#NULL!',
      '#NUM!',
      '#REF!',
      '#VALUE!',
    ]);
    for (const code of FORMULA_ERRORS) expect(isFormulaError(code)).toBe(true);
    for (const code of ['#SPILL!', '#div/0!', '#N/A ', '', '__proto__', 'constructor'])
      expect(isFormulaError(code)).toBe(false);
  });
});

describe('the text of a number (18.17.5.3, design D1)', () => {
  test('the shortest text that reads back as the same double', () => {
    const cases: [number, string][] = [
      [0, '0'],
      [-0, '0'],
      [1, '1'],
      [-5, '-5'],
      [0.1 + 0.2, '0.30000000000000004'],
      [0.105, '0.105'],
      [21.5, '21.5'],
      [123456789012345680, '123456789012345680'],
      [1e21, '1E+21'],
      [1.5e-7, '1.5E-7'],
      [Number.MAX_VALUE, '1.7976931348623157E+308'],
      [Number.MIN_VALUE, '5E-324'],
      [-2.5e-300, '-2.5E-300'],
    ];
    for (const [value, text] of cases) expect(numberText(value)).toBe(text);
  });

  test('every text has the lexical form of 18.17.5.3 and reads back exactly', () => {
    // A fixed sequence of doubles over many magnitudes, from an inline generator.
    let seed = 0x2f6b4a1d;
    const next = () => {
      seed = (seed + 0x6d2b79f5) | 0;
      let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
      t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
      return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
    };
    const form = /^-?\d+(\.\d+)?(E[+-]\d+)?$/;
    for (let i = 0; i < 2000; i += 1) {
      const value = (next() - 0.5) * 10 ** Math.floor(next() * 600 - 300);
      const text = numberText(value);
      expect(text).toMatch(form);
      expect(Number(text)).toBe(value === 0 ? 0 : value);
    }
  });

  test('a value that is not finite has no text, and is #NUM! as a result', () => {
    expect(() => numberText(Infinity)).toThrow(RangeError);
    expect(() => numberText(NaN)).toThrow(RangeError);
    expect(numberResult(Infinity)).toEqual(errorValue('#NUM!'));
    expect(numberResult(-Infinity)).toEqual(errorValue('#NUM!'));
    expect(numberResult(NaN)).toEqual(errorValue('#NUM!'));
    expect(numberResult(-0)).toEqual({ kind: 'number', value: 0 });
    expect(Object.is((numberResult(-0) as { value: number }).value, 0)).toBe(true);
  });
});

describe('conversions (18.17.2.6, design D3)', () => {
  test('to a number', () => {
    expect(toNumber(num(2.5))).toBe(2.5);
    expect(toNumber(EMPTY)).toBe(0);
    expect(toNumber(bool(true))).toBe(1);
    expect(toNumber(bool(false))).toBe(0);
    expect(toNumber(str('12'))).toBe(12);
    expect(toNumber(str('-007'))).toBe(-7);
    expect(toNumber(str('+3'))).toBe(3);
    // Text of ASCII letters is #VALUE! (18.17.2.2, "abc"+1).
    expect(toNumber(str('abc'))).toEqual(errorValue('#VALUE!'));
    // Every other text depends on the locale.
    for (const text of ['1.5', '10%', '1,5', ' 1', '1 ', '', '-', '+', '1e3', 'a1', '\u0661'])
      expect(toNumber(str(text))).toEqual(unsupported('text-conversion'));
    // Digits past the largest double are #NUM!, as a literal is (18.17.5.4).
    expect(toNumber(str('9'.repeat(400)))).toEqual(errorValue('#NUM!'));
    expect(toNumber(str('0'.repeat(500) + '1'))).toBe(1);
    expect(toNumber(str('-000'))).toBe(0);
    expect(Object.is(toNumber(str('-0')), 0)).toBe(true);
  });

  test('digits just above the largest double are #NUM!, before any rounding (18.17.5.4)', () => {
    const largest = 2n ** 1024n - 2n ** 971n;
    // largest + 1 converts to the largest double, but its raw value is above it.
    expect(Number(String(largest + 1n))).toBe(Number.MAX_VALUE);
    for (const sign of ['', '+', '-'])
      for (const zeros of ['', '0', '000'])
        for (const above of [largest + 1n, largest + 2n ** 970n, 10n ** 309n, 10n ** 400n])
          expect(toNumber(str(`${sign}${zeros}${above}`))).toEqual(errorValue('#NUM!'));
    // The largest double itself, and the digits below it, are numbers.
    for (const zeros of ['', '00']) {
      expect(toNumber(str(`${zeros}${largest}`))).toBe(Number.MAX_VALUE);
      expect(toNumber(str(`+${zeros}${largest}`))).toBe(Number.MAX_VALUE);
      expect(toNumber(str(`-${zeros}${largest}`))).toBe(-Number.MAX_VALUE);
    }
    expect(toNumber(str(String(largest - 1n)))).toBe(Number.MAX_VALUE);
    expect(toNumber(str(String(10n ** 308n)))).toBe(1e308);
    expect(toNumber(str('9'.repeat(308)))).toBe(Number('9'.repeat(308)));
    expect(toNumber(errorValue('#N/A'))).toEqual(errorValue('#N/A'));
  });

  test('to text', () => {
    expect(toText(str('a'))).toBe('a');
    expect(toText(EMPTY)).toBe('');
    expect(toText(num(12))).toBe('12');
    expect(toText(num(-5))).toBe('-5');
    expect(toText(num(-0))).toBe('0');
    expect(toText(num(999999999999999))).toBe('999999999999999');
    // A fraction, 10^15 and more, and a logical value depend on the locale.
    for (const value of [num(1.5), num(1e15), num(-1e15), num(1e300), bool(true), bool(false)])
      expect(toText(value)).toEqual(unsupported('text-conversion'));
    expect(toText(errorValue('#REF!'))).toEqual(errorValue('#REF!'));
  });

  test('to a logical value', () => {
    expect(toLogical(bool(false))).toBe(false);
    expect(toLogical(num(-0.5))).toBe(true);
    expect(toLogical(num(0))).toBe(false);
    expect(toLogical(EMPTY)).toBe(false);
    expect(toLogical(str('TRUE'))).toEqual(unsupported('text-conversion'));
    expect(toLogical(errorValue('#NULL!'))).toEqual(errorValue('#NULL!'));
  });

  test('the measured record agrees on the conversions that it decides', () => {
    // TRUE+1: 18.17.2.2 does not specify a logical operand; the record gives 2 (D5).
    expect(measured('TruePlusOne', 'A1')).toEqual({
      t: 'n',
      v: String((toNumber(bool(true)) as number) + 1),
    });
    expect(measured('Ops', 'A20')).toEqual({
      t: 'n',
      v: String((toNumber(str('12')) as number) + 1),
    });
    expect(measured('Ops', 'A18')).toEqual(asCell(toNumber(str('abc')) as CalculatedValue));
    // "abc"/0 is #VALUE!, not #DIV/0!: the conversion comes before the division (18.17.2.2).
    expect(measured('Ops', 'A19')).toEqual(asCell(toNumber(str('abc')) as CalculatedValue));
    // "1.5"+1 is 2.5 in the record; the engine gives text-conversion (case TextConversion!B3).
    expect(measured('TextConversion', 'B3')).toEqual({ t: 'n', v: '2.5' });
    expect(toNumber(str('1.5'))).toEqual(unsupported('text-conversion'));
  });
});

describe('two operands that stop an operator', () => {
  test('an unsupported operand first, then the left error', () => {
    const left = errorValue('#N/A');
    const right = errorValue('#VALUE!');
    expect(firstStop(left, right)).toBe(left);
    expect(firstStop(num(1), right)).toBe(right);
    expect(firstStop(num(1), EMPTY)).toBeUndefined();
    const why = unsupported('unknown-input', 'B2');
    expect(firstStop(left, why)).toBe(why);
    expect(firstStop(why, unsupported('text-conversion'))).toBe(why);
    // The record gives the left error of #N/A+#VALUE! (TwoErrors!A1).
    expect(measured('TwoErrors', 'A1')).toEqual(asCell(firstStop(left, right) as CalculatedValue));
  });
});

describe('comparisons (18.17.2.2, design D3)', () => {
  const cmp = (op: ComparisonOperator, a: OperandValue, b: OperandValue) => compareValues(op, a, b);
  const t: CalculatedValue = { kind: 'boolean', value: true };
  const f: CalculatedValue = { kind: 'boolean', value: false };

  test('numbers, then texts, then logical values', () => {
    expect(cmp('<', num(1e300), str(''))).toEqual(t);
    expect(cmp('<', str('zzz'), bool(false))).toEqual(t);
    expect(cmp('>', bool(false), num(5))).toEqual(t);
    expect(cmp('=', num(12), str('12'))).toEqual(f);
    expect(cmp('<>', num(12), str('12'))).toEqual(t);
    expect(cmp('<', bool(false), bool(true))).toEqual(t);
    expect(cmp('>=', num(3), num(3))).toEqual(t);
    expect(cmp('<=', num(-1), num(-2))).toEqual(f);
  });

  test('an empty operand compares as 0, "", or FALSE', () => {
    expect(cmp('=', EMPTY, num(0))).toEqual(t);
    expect(cmp('=', EMPTY, str(''))).toEqual(t);
    expect(cmp('=', EMPTY, bool(false))).toEqual(t);
    expect(cmp('=', str(''), EMPTY)).toEqual(t);
    expect(cmp('<', EMPTY, num(-1))).toEqual(f);
    expect(cmp('<', EMPTY, str('a'))).toEqual(t);
    expect(cmp('=', EMPTY, EMPTY)).toEqual(t);
    expect(cmp('<', EMPTY, EMPTY)).toEqual(f);
    expect(cmp('>=', EMPTY, EMPTY)).toEqual(t);
    for (const ref of ['B1', 'C1', 'D1']) expect(measured('EmptyCompare', ref)).toEqual(asCell(t));
  });

  test('ASCII texts without case', () => {
    expect(cmp('=', str('a'), str('A'))).toEqual(t);
    expect(cmp('=', str('a-b!'), str('A-B!'))).toEqual(t);
    expect(cmp('<', str('a'), str('B'))).toEqual(t);
    expect(cmp('<', str('a b'), str('ab'))).toEqual(t);
    expect(cmp('<', str('1'), str('a'))).toEqual(t);
    expect(cmp('>', str('b'), str('a'))).toEqual(t);
    expect(cmp('<', str(''), str('0'))).toEqual(t);
    expect(cmp('<=', str('ABC'), str('abc'))).toEqual(t);
  });

  test('the measured record agrees on the comparisons that it decides', () => {
    const cases: [string, string, CalculatedValue | ReturnType<typeof compareValues>][] = [
      ['NumberLessText', 'A1', cmp('<', num(1), str('a'))],
      ['TextEqualCase', 'A1', cmp('=', str('a'), str('A'))],
      ['TextLessCase', 'A1', cmp('<', str('a'), str('B'))],
      ['TextLessSpace', 'A1', cmp('<', str('a b'), str('ab'))],
      ['DigitLessLetter', 'A1', cmp('<', str('1'), str('a'))],
      ['Ops', 'A24', cmp('<>', num(1), num(2))],
      ['Ops', 'A27', cmp('>', str('b'), str('a'))],
      ['Ops', 'A28', cmp('>=', num(3), num(3))],
      // 1&2=12: the text "12" and the number 12 are not equal.
      ['Ops', 'A12', cmp('=', str('12'), num(12))],
    ];
    for (const [sheet, ref, value] of cases)
      expect([sheet, ref, measured(sheet, ref)]).toEqual([
        sheet,
        ref,
        asCell(value as CalculatedValue),
      ]);
  });

  test('a text comparison outside ASCII, or an order of other ASCII text, is text-locale', () => {
    const locale = unsupported('text-locale');
    expect(cmp('=', str('\u00e9'), str('\u00c9'))).toEqual(locale);
    expect(cmp('=', str('\u00e9'), str('\u00e9'))).toEqual(locale);
    expect(cmp('<>', str('a'), str('\u017f'))).toEqual(locale);
    expect(cmp('<', str('a-b'), str('ab'))).toEqual(locale);
    expect(cmp('<', str('a'), str('\t'))).toEqual(locale);
    // A text against a number, or against an empty operand, compares no text.
    expect(cmp('<', str('\u00e9'), num(1))).toEqual(f);
    expect(cmp('=', str('\u00e9'), EMPTY)).toEqual(locale);
    // The record gives TRUE for "é"="É"; the engine gives text-locale (case TextConversion!B6).
    expect(measured('TextConversion', 'B6')).toEqual({ t: 'b', v: '1' });
  });

  test('an error or an unsupported operand stops a comparison', () => {
    expect(cmp('=', errorValue('#N/A'), errorValue('#REF!'))).toEqual(errorValue('#N/A'));
    expect(cmp('<', num(1), errorValue('#REF!'))).toEqual(errorValue('#REF!'));
    const why = unsupported('unknown-input', 'A1');
    expect(compareValues('=', errorValue('#N/A'), why)).toBe(why);
  });

  test('0.1+0.2=0.3 is false in doubles; the record holds TRUE (double-arithmetic)', () => {
    expect(cmp('=', num(0.1 + 0.2), num(0.3))).toEqual(f);
    expect(measured('Doubles', 'A2')).toEqual({ t: 'b', v: '1' });
  });
});
