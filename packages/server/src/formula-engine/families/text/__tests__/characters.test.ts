/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The character calls of the scalar text family: CHAR (ECMA-376 Part 1, 18.17.7.35), CODE
// (18.17.7.41), CLEAN (18.17.7.40), EXACT (18.17.7.112), T (18.17.7.315), PROPER (18.17.7.262),
// ASC (18.17.7.11) and JIS (18.17.7.187).
import { describe, expect, test } from 'bun:test';
import { evalText, value } from './text-eval';

const cases = (rows: readonly (readonly [string, string])[]) => {
  for (const [formula, want] of rows) expect([formula, value(formula)]).toEqual([formula, want]);
};

describe('the examples of each subclause', () => {
  test('CHAR, CODE, CLEAN and EXACT', () => {
    cases([
      ['CHAR(65)', '"A"'],
      ['CODE("abc")', '97'],
      ['CLEAN("A" & CHAR(2) & "BC")', '"ABC"'],
      ['LEN(CLEAN("A" & CHAR(2) & "BC"))', '3'],
      ['EXACT("ABC","ABC")', 'TRUE'],
      ['EXACT("ABC","ABCD")', 'FALSE'],
      ['EXACT("Abc","aBC")', 'FALSE'],
      ['EXACT("","")', 'TRUE'],
    ]);
    expect(value('CHAR(A10)', { cells: { A10: 65 } })).toBe('"A"');
    expect(value('CODE(A10)', { cells: { A10: 'abc' } })).toBe('97');
  });

  test('T, PROPER, ASC and JIS', () => {
    cases([
      ['T("Hello")', '"Hello"'],
      ['T(123)', '""'],
      ['LEN(T(123))', '0'],
      ['PROPER("12aBC d123aD#$%sd^")', '"12Abc D123Ad#$%Sd^"'],
      ['ASC("ＡＢＣ")', '"ABC"'],
      ['JIS("ABC")', '"ＡＢＣ"'],
      ['ASC("        ")', '"        "'],
      ['JIS("         ")', '"         "'],
    ]);
  });
});

describe('the probe cells and simple values', () => {
  test('probe cells: empty, text, error and the implicit intersection', () => {
    cases([
      ['CHAR(Z2)', '"\\u0001"'],
      ['CHAR(Z3)', '"\\u0002"'],
      ['CHAR(Z4)', '#VALUE!'],
      ['CHAR(Z5)', '#N/A'],
      ['CLEAN(Z1)', '""'],
      ['CLEAN(Z3)', '"2"'],
      ['CODE(Z3)', '50'],
      ['CODE(Z4)', '120'],
      ['CODE(Z5)', '#N/A'],
      ['EXACT(Z1,"abc")', 'FALSE'],
      ['EXACT(Z5,"abc")', '#N/A'],
      ['EXACT("ABC",Z5)', '#N/A'],
      ['T(Z1)', '""'],
      ['T(Z2)', '""'],
      ['T(Z3)', '"2"'],
      ['T(Z5)', '#N/A'],
      ['PROPER(Z4)', '"X"'],
      ['ASC(Z1)', '""'],
      ['JIS(Z4)', '"ｘ"'],
      ['ASC(Z5)', '#N/A'],
    ]);
    // The row of the formula cell meets Y1:Y3 at Y2 (18.17.2.4).
    expect(value('CHAR(Y1:Y3)')).toBe('"\\u0002"');
    expect(value('T(Y1:Y3)')).toBe('""');
    expect(value('JIS(Y1:Y3)')).toBe('"2"');
    expect(value('T(B1:B5)', { at: { row: 12, col: 7 } })).toBe('#VALUE!');
  });

  test('simple values', () => {
    cases([
      ['CHAR(1)', '"\\u0001"'],
      ['CHAR(65.9)', '"A"'],
      ['CLEAN("a"&CHAR(9)&"b")', '"ab"'],
      ['CLEAN("a"&CHAR(31))', '"a"'],
      ['CLEAN("")', '""'],
      ['CODE(" ")', '32'],
      ['CODE(1)', '49'],
      ['EXACT(1,"1")', 'TRUE'],
      ['T(1)', '""'],
      ['T(TRUE)', '""'],
      ['T({1,"a"})', '""'],
      ['PROPER("aBC d")', '"Abc D"'],
      ['PROPER("o\'neil 2nd")', '"O\'Neil 2Nd"'],
      ['PROPER("")', '""'],
      ['ASC("ABC")', '"ABC"'],
      ['ASC("  ")', '"  "'],
      ['JIS("  ")', '"  "'],
      ['JIS("")', '""'],
    ]);
  });
});

describe('results that a subclause states', () => {
  test('CODE of "" is #VALUE! (18.17.7.41)', () => {
    expect(value('CODE("")')).toBe('#VALUE!');
    expect(value('CODE(Z1)')).toBe('#VALUE!');
  });

  test('CLEAN removes U+0000 to U+001F only (18.17.7.40)', () => {
    expect(value('CLEAN(CHAR(127))')).toBe('"\x7f"');
    expect(value('LEN(CLEAN(CHAR(1)&CHAR(31)&CHAR(32)&CHAR(127)))')).toBe('2');
    expect(value('LEN(CLEAN(A1))', { cells: { A1: '\u0000a' } })).toBe('1');
  });

  test('CHAR and CODE use ISO-8859-1 (18.17.7.35)', () => {
    expect(value('CHAR(255)')).toBe('"ÿ"');
    expect(value('CHAR(233)')).toBe('"é"');
    expect(value('CODE("ÿ")')).toBe('255');
    expect(value('CODE(CHAR(128))')).toBe('128');
  });
});

describe('boundaries and refusals', () => {
  test('a logical value or a number that is not an integer has no text (design D3)', () => {
    cases([
      ['ASC(Z2)', 'text-conversion'],
      ['JIS(1.5)', 'text-conversion'],
      ['CLEAN(1.5)', 'text-conversion'],
      ['CODE(Z2)', 'text-conversion'],
      ['EXACT(TRUE,"TRUE")', 'text-conversion'],
      ['PROPER(Z2)', 'text-conversion'],
    ]);
  });

  test('characters outside each supported set', () => {
    cases([
      // 18.17.7.35 takes a code of 1 to 255.
      ['CHAR(-1)', 'function-not-calculated CHAR'],
      ['CHAR(0)', 'function-not-calculated CHAR'],
      ['CHAR(0.5)', 'function-not-calculated CHAR'],
      ['CHAR(Z1)', 'function-not-calculated CHAR'],
      ['CHAR(255.9)', '"ÿ"'],
      ['CHAR(256)', 'function-not-calculated CHAR'],
      ['CODE("Ā")', 'text-locale'],
      ['PROPER("élan")', 'text-locale'],
      ['JIS("ｱ")', 'text-locale'],
      ['ASC("é")', 'text-locale'],
      ['JIS("～")', '"～"'],
      ['ASC("～ｚ")', '"~z"'],
    ]);
  });

  test('JIS converts nothing in a text without a half-width letter or katakana', () => {
    cases([
      ['JIS("12")', '"12"'],
      ['JIS("~!")', '"~!"'],
      ['JIS("1 2")', '"1 2"'],
      ['JIS("Ａ1")', '"Ａ1"'],
      ['JIS(12)', '"12"'],
      ['JIS(Z1)', '""'],
    ]);
  });

  test('JIS converts letters only, and refuses other half-width characters beside them', () => {
    cases([
      ['JIS("azAZ")', '"ａｚＡＺ"'],
      ['JIS("Ａb１")', '"Ａｂ１"'],
      ['JIS("A1")', 'function-not-calculated JIS'],
      ['JIS("a b")', 'function-not-calculated JIS'],
      ['JIS("a!")', 'function-not-calculated JIS'],
      ['JIS("aé")', 'text-locale'],
      ['JIS("1ｱ")', 'text-locale'],
    ]);
  });

  test('an unsupported argument, then the leftmost error, then a conversion (design D3)', () => {
    expect(value('EXACT(1/0,CHAR(-1))')).toBe('function-not-calculated CHAR');
    expect(value('EXACT(Z5,1.5)')).toBe('#N/A');
    expect(value('EXACT(1/0,Z5)')).toBe('#DIV/0!');
  });

  test('each code unit is one step, and a long text reaches the step cap', () => {
    const cells = { A1: 'a'.repeat(1000) };
    const short = evalText('CLEAN(A1)', { cells, limits: { maxRunSteps: 2500 } });
    expect(short.value).toBe(`"${'a'.repeat(1000)}"`);
    expect(evalText('CLEAN(A1)', { cells, limits: { maxRunSteps: 1500 } }).value).toBe('limit');
    expect(evalText('PROPER(A1)', { cells, limits: { maxRunSteps: 1500 } }).value).toBe('limit');
    expect(evalText('EXACT(A1,A1)', { cells, limits: { maxRunSteps: 999 } }).value).toBe('limit');
    expect(evalText('JIS(A1)', { cells, limits: { maxTextCodeUnits: 999 } }).value).toBe('limit');
  });
});
