/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The numeral conversions of the additional math family: BASE, DECIMAL and ARABIC. Each expected
// value is the positional or classic Roman numeral, worked out by hand. The ROMAN cross-check
// uses the arithmetic family, whose form 0 follows 18.17.7.277.
import { describe, expect, test } from 'bun:test';
import { entries as arithmetic } from '../../arithmetic/index';
import { entries } from '../index';
import { check, PROBES, refused, run } from './eval';

describe('additional math family: BASE', () => {
  test('digits 0 to 9 in radices 2 to 36, with zero padding', () => {
    check([
      ['BASE(7,2)', '"111"'],
      ['BASE(0,2)', '"0"'],
      ['BASE(255,8)', '"377"'],
      ['BASE(9,16)', '"9"'],
      ['BASE(36,36)', '"10"'],
      ['BASE(100,10,5)', '"00100"'],
      ['BASE(100,10,2)', '"100"'],
      ['BASE(100,10,0)', '"100"'],
      ['BASE(9007199254740991,2)', `"${'1'.repeat(53)}"`],
      ['BASE(9007199254740991,10)', '"9007199254740991"'],
      ['BASE(Z3,Z3)', '"10"'],
      ['BASE(Z2,2,Z3)', '"01"'],
    ]);
  });

  test('a letter digit, a fraction, a negative value and a radix or length outside are refused', () => {
    check([
      ['BASE(255,16)', refused('BASE')],
      ['BASE(10,11)', refused('BASE')],
      ['BASE(35,36)', refused('BASE')],
      ['BASE(1.5,2)', refused('BASE')],
      ['BASE(-1,2)', refused('BASE')],
      ['BASE(9007199254740992,2)', refused('BASE')],
      ['BASE(5,1)', refused('BASE')],
      ['BASE(5,37)', refused('BASE')],
      ['BASE(5,2.5)', refused('BASE')],
      ['BASE(5,2,-1)', refused('BASE')],
      ['BASE(5,2,1.5)', refused('BASE')],
      ['BASE(5,2,256)', refused('BASE')],
      ['BASE(5,2,1E+300)', refused('BASE')],
      ['BASE(5,2,)', refused('BASE')],
      ['BASE(5)', refused('BASE')],
      ['BASE(Z4,2)', '#VALUE!'],
      ['BASE(Z5,1/0)', '#N/A'],
      ['BASE(5,2,Z5)', '#N/A'],
    ]);
  });

  test('the longest padding, its steps and its text units', () => {
    const longest = run('BASE(5,2,255)');
    expect(longest.value).toBe(`"${'0'.repeat(252)}101"`);
    // Four nodes, then one step for each code unit of the result.
    expect(longest.steps).toBe(4 + 255);
    expect(longest.textUnits).toBe(255);
    expect(run('BASE(7,2)')).toMatchObject({ steps: 6, textUnits: 3 });
    expect(run('BASE(5,2,255)', { limits: { maxRunSteps: 200 } }).value).toBe('limit');
    expect(run('BASE(5,2,255)', { limits: { maxTextCodeUnits: 200 } }).value).toBe('limit');
  });
});

describe('additional math family: DECIMAL', () => {
  test('decimal digits below the radix', () => {
    check([
      ['DECIMAL("101",2)', 5],
      ['DECIMAL("777",8)', 511],
      ['DECIMAL("0",2)', 0],
      ['DECIMAL("00012",3)', 5],
      ['DECIMAL("10",36)', 36],
      ['DECIMAL("9007199254740991",10)', 9007199254740991],
      ['DECIMAL(101,2)', 5],
      ['DECIMAL(B1,2)', 5],
      ['DECIMAL(B1,Z3)', 5],
    ]);
  });

  test('a letter, a sign, a space, a digit at or above the radix and a value past 2^53 are refused', () => {
    check([
      ['DECIMAL("FF",16)', refused('DECIMAL')],
      ['DECIMAL("ff",16)', refused('DECIMAL')],
      ['DECIMAL("2",2)', refused('DECIMAL')],
      ['DECIMAL("19",9)', refused('DECIMAL')],
      ['DECIMAL("",2)', refused('DECIMAL')],
      ['DECIMAL("+1",10)', refused('DECIMAL')],
      ['DECIMAL("-1",10)', refused('DECIMAL')],
      ['DECIMAL(" 1",10)', refused('DECIMAL')],
      ['DECIMAL("1 ",10)', refused('DECIMAL')],
      ['DECIMAL("1.5",10)', refused('DECIMAL')],
      ['DECIMAL("9007199254740992",10)', refused('DECIMAL')],
      ['DECIMAL("1",1)', refused('DECIMAL')],
      ['DECIMAL("1",37)', refused('DECIMAL')],
      ['DECIMAL("1",2.5)', refused('DECIMAL')],
      ['DECIMAL(Z1,2)', refused('DECIMAL')],
      ['DECIMAL(Z4,2)', refused('DECIMAL')],
      ['DECIMAL("1",)', refused('DECIMAL')],
    ]);
  });

  test('conversion and error order: the text, then the radix', () => {
    check([
      ['DECIMAL(Z5,1/0)', '#N/A'],
      ['DECIMAL(1/0,Z5)', '#DIV/0!'],
      ['DECIMAL("101",Z5)', '#N/A'],
      ['DECIMAL("101",Z4)', '#VALUE!'],
      ['DECIMAL(Z5,COT(0))', refused('COT')],
      // A logical value and a fraction give no text (design D3).
      ['DECIMAL(Z2,2)', 'text-conversion'],
      ['DECIMAL(1.5,10)', 'text-conversion'],
    ]);
  });

  test('the text cap: 255 code units, each counted before the read', () => {
    const at = (text: string) => ({ ...PROBES, D1: text });
    const ones = (n: number) => `${'0'.repeat(n - 1)}1`;
    expect(run('DECIMAL(D1,2)', { cells: at(ones(255)) }).value).toBe('1');
    expect(run('DECIMAL(D1,2)', { cells: at(ones(256)) }).value).toBe(refused('DECIMAL'));
    // 2^52 in radix 2 is 53 digits.
    expect(run('DECIMAL(D1,2)', { cells: at(`1${'0'.repeat(52)}`) }).value).toBe(
      '4503599627370496'
    );
    expect(run('DECIMAL(D1,2)', { cells: at(`1${'0'.repeat(53)}`) }).value).toBe(
      refused('DECIMAL')
    );
    // A long text counts its code units before any digit is read: the step cap stops it.
    const long = at('1'.repeat(100_000));
    expect(run('DECIMAL(D1,2)', { cells: long, limits: { maxRunSteps: 1000 } }).value).toBe(
      'limit'
    );
    expect(run('DECIMAL("101",2)').steps).toBe(3 + 3);
  });
});

describe('additional math family: ARABIC', () => {
  test('classic upper-case numerals from 1 to 3999', () => {
    check([
      ['ARABIC("I")', 1],
      ['ARABIC("IV")', 4],
      ['ARABIC("IX")', 9],
      ['ARABIC("XIV")', 14],
      ['ARABIC("XL")', 40],
      ['ARABIC("XC")', 90],
      ['ARABIC("CD")', 400],
      ['ARABIC("CDXCIX")', 499],
      ['ARABIC("MMXIII")', 2013],
      ['ARABIC("MCMXCIX")', 1999],
      ['ARABIC("MMMDCCCLXXXVIII")', 3888],
      ['ARABIC("MMMCMXCIX")', 3999],
      ['ARABIC(B2)', 1999],
    ]);
  });

  test('other forms, lower case, empty text and other text are refused', () => {
    check([
      ['ARABIC("IIII")', refused('ARABIC')],
      ['ARABIC("IC")', refused('ARABIC')],
      ['ARABIC("VX")', refused('ARABIC')],
      ['ARABIC("IIX")', refused('ARABIC')],
      ['ARABIC("XM")', refused('ARABIC')],
      ['ARABIC("LDVLIV")', refused('ARABIC')],
      ['ARABIC("ID")', refused('ARABIC')],
      ['ARABIC("VV")', refused('ARABIC')],
      ['ARABIC("DD")', refused('ARABIC')],
      ['ARABIC("CMCM")', refused('ARABIC')],
      ['ARABIC("MMMM")', refused('ARABIC')],
      ['ARABIC("mcmxcix")', refused('ARABIC')],
      ['ARABIC(B3)', refused('ARABIC')],
      ['ARABIC("")', refused('ARABIC')],
      ['ARABIC(Z1)', refused('ARABIC')],
      ['ARABIC(" X")', refused('ARABIC')],
      ['ARABIC("X ")', refused('ARABIC')],
      ['ARABIC("-X")', refused('ARABIC')],
      ['ARABIC("XA")', refused('ARABIC')],
      ['ARABIC(5)', refused('ARABIC')],
      ['ARABIC("MMMDCCCLXXXVIIII")', refused('ARABIC')],
      ['ARABIC(Z5)', '#N/A'],
      ['ARABIC(Z2)', 'text-conversion'],
      ['ARABIC(COT(0))', refused('COT')],
      ['ARABIC()', refused('ARABIC')],
      ['ARABIC("I","I")', refused('ARABIC')],
    ]);
  });

  test('an undecided inner numeral keeps its own refusal', () => {
    const functions = new Map([...arithmetic(), ...entries()]);
    expect(run('ARABIC(ROMAN(95,1))', { functions }).value).toBe(refused('ROMAN'));
    expect(run('ARABIC(ROMAN(499,1))', { functions }).value).toBe(refused('ARABIC'));
  });

  for (let start = 1; start <= 3999; start += 500) {
    const last = Math.min(3999, start + 499);
    test(`ARABIC reads the classic numerals from ${start} through ${last}`, () => {
      const functions = new Map([...arithmetic(), ...entries()]);
      const wrong: string[] = [];
      for (let n = start; n <= last; n += 1) {
        const classic = run(`ROMAN(${n},0)`, { functions }).value;
        if (run(`ARABIC(ROMAN(${n},0))`, { functions }).value !== String(n)) wrong.push(`0:${n}`);
        for (let form = 1; form <= 4; form += 1) {
          const other = run(`ROMAN(${n},${form})`, { functions }).value;
          const back = run(`ARABIC(ROMAN(${n},${form}))`, { functions }).value;
          // Only an available numeral reaches ARABIC. See ROMAN (18.17.7.277).
          const expected =
            other === classic ? String(n) : other === refused('ROMAN') ? other : refused('ARABIC');
          if (back !== expected) wrong.push(`${form}:${n}`);
        }
      }
      expect(wrong).toEqual([]);
    });
  }

  test('steps: the text, each letter pair read, and the check of the classic form', () => {
    // Two nodes, 7 code units read, 7 letters matched, and 15 for the classic form.
    expect(run('ARABIC("MCMXCIX")').steps).toBe(2 + 7 + 7 + 15);
    // A text past 15 code units is refused after its read, with no letter matched.
    expect(run('ARABIC("XXXXXXXXXXXXXXXX")').steps).toBe(2 + 16);
  });
});
