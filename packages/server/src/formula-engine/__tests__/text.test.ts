/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The text group of design D5 (workbook-formulas task 6.3): the `&` operator (ECMA-376 Part 1,
// 18.17.2.2), CONCATENATE (18.17.7.46), LEN (18.17.7.193), LEFT (18.17.7.191), RIGHT
// (18.17.7.275), MID (18.17.7.210), UPPER (18.17.7.335), LOWER (18.17.7.203), and TRIM
// (18.17.7.329).
import { describe, expect, test } from 'bun:test';
import { evalAt, value } from './function-eval';
import type { MemoryCell } from './memory-source';

describe('the examples of each subclause (18.17.7)', () => {
  test('CONCATENATE and LEN', () => {
    expect(value('CONCATENATE("text")')).toBe('"text"');
    expect(value('CONCATENATE("The total is ",A10," units")', { A10: 43 })).toBe(
      '"The total is 43 units"'
    );
    expect(value('CONCATENATE(3," + ",4," = ",3+4)')).toBe('"3 + 4 = 7"');
    expect(value('LEN("abc")')).toBe('3');
    expect(value('LEN(A10)', { A10: 'abc' })).toBe('3');
  });

  test('LEFT, RIGHT, and MID', () => {
    const cells = { A10: 'xyz123' };
    expect(value('LEFT("abcdef",2)')).toBe('"ab"');
    expect(value('LEFT(A10,4)', cells)).toBe('"xyz1"');
    expect(value('RIGHT("abcdef",2)')).toBe('"ef"');
    expect(value('RIGHT(A10,4)', cells)).toBe('"z123"');
    expect(value('MID("abcdef",3,2)')).toBe('"cd"');
    expect(value('MID(A10,4,1)', cells)).toBe('"1"');
    expect(value('MID("abcdef",4,5)')).toBe('"def"');
  });

  test('UPPER, LOWER, and TRIM', () => {
    const cells = { A10: '234FRTqwc$#%' };
    expect(value('UPPER("AbCd123#$%^")')).toBe('"ABCD123#$%^"');
    expect(value('UPPER(A10)', cells)).toBe('"234FRTQWC$#%"');
    expect(value('LOWER("AbCd123#$%^")')).toBe('"abcd123#$%^"');
    expect(value('LOWER(A10)', cells)).toBe('"234frtqwc$#%"');
    expect(value('TRIM("         abc    def     ")')).toBe('"abc def"');
  });

  test('the & operator (18.17.2.2) and its scenarios', () => {
    expect(value('"Total "&A1', { A1: 12 })).toBe('"Total 12"');
    expect(value('"Total "&A1', { A1: 1.5 })).toBe('text-conversion');
    expect(value('"a"&1+2')).toBe('"a3"');
    expect(value('1&2=12')).toBe('FALSE');
  });
});

describe('typed values (design D3)', () => {
  test('a value to text: integers below 10^15, an empty value, and no other number', () => {
    expect(value('999999999999999&""')).toBe('"999999999999999"');
    expect(value('-5&""')).toBe('"-5"');
    expect(value('-0&""')).toBe('"0"');
    expect(value('1E+15&""')).toBe('text-conversion');
    expect(value('TRUE&""')).toBe('text-conversion');
    expect(value('"x"&A9')).toBe('"x"');
    expect(value('LEN(12345)')).toBe('5');
    expect(value('LEN(1.5)')).toBe('text-conversion');
    expect(value('LEN(A9)')).toBe('0');
    expect(value('UPPER(12)')).toBe('"12"');
  });

  test('a count or a position: its integer part, a negative count, a start below 1', () => {
    expect(value('LEFT("abc")')).toBe('"a"');
    expect(value('LEFT("abc",0)')).toBe('""');
    expect(value('LEFT("abc",1.5)')).toBe('"a"');
    expect(value('LEFT("abc",-0.5)')).toBe('#VALUE!');
    expect(value('LEFT("abc",-1)')).toBe('#VALUE!');
    expect(value('LEFT("abc","2")')).toBe('"ab"');
    expect(value('LEFT("abc","x")')).toBe('#VALUE!');
    expect(value('LEFT("abc",TRUE)')).toBe('"a"');
    expect(value('RIGHT("abc",0)')).toBe('""');
    expect(value('RIGHT("abc",-0.5)')).toBe('#VALUE!');
    expect(value('MID("abcdef",2.5,2)')).toBe('"bc"');
    expect(value('MID("abcdef",0,2)')).toBe('#VALUE!');
    expect(value('MID("abcdef",0.5,2)')).toBe('#VALUE!');
    expect(value('MID("abcdef",1,-1)')).toBe('#VALUE!');
    expect(value('MID("abcdef",1,0)')).toBe('""');
  });

  test('a count or a position past the end takes the rest, with no work by its size', () => {
    expect(value('LEFT("abc",1E+300)')).toBe('"abc"');
    expect(value('RIGHT("abc",1E+300)')).toBe('"abc"');
    expect(value('MID("abc",5,1)')).toBe('""');
    expect(value('MID("abcdef",1E+300,1)')).toBe('""');
    expect(value('MID("abcdef",2,1E+300)')).toBe('"bcdef"');
    expect(evalAt('LEFT("abc",1E+300)').steps).toBe(evalAt('LEFT("abc",3)').steps);
  });

  test('UPPER and LOWER change ASCII only; TRIM removes U+0020 only', () => {
    expect(value('UPPER("\u00e9")')).toBe('text-locale');
    expect(value('LOWER("\u00c9")')).toBe('text-locale');
    expect(value('LOWER("a\u0130")')).toBe('text-locale');
    expect(value('TRIM(" a\tb ")')).toBe(JSON.stringify('a\tb'));
    expect(value('TRIM("\u00a0a ")')).toBe('"\u00a0a"');
    expect(value('TRIM("   ")')).toBe('""');
    expect(value('LEN(TRIM(""))')).toBe('0');
  });
});

describe('stops (design D3, D6)', () => {
  const X: Record<string, MemoryCell> = { A1: { f: 'X()' }, B1: { f: 'Y()' } };

  test('an unsupported argument first, then the leftmost error, then conversions', () => {
    expect(evalAt('LEFT(1/0,A1)', X)).toMatchObject({
      value: 'input-not-calculated A1',
      events: ['A1'],
    });
    expect(value('LEFT(1/0,"x")')).toBe('#DIV/0!');
    expect(value('MID("a",#N/A,1/0)')).toBe('#N/A');
    expect(value('MID(1.5,#N/A,1)')).toBe('#N/A');
    expect(value('LEFT(1.5,"x")')).toBe('text-conversion');
    expect(evalAt('#N/A&A1', X)).toMatchObject({
      value: 'input-not-calculated A1',
      events: ['A1'],
    });
  });

  test('CONCATENATE gives the value of the chain of & over its arguments', () => {
    const operands = ['"a"', '1', '1.5', 'TRUE', '#N/A', '1/0', 'A1', 'A9'];
    for (const a of operands)
      for (const b of operands)
        for (const c of operands) {
          const chain = value(`${a}&${b}&${c}`, X);
          expect([a, b, c, value(`CONCATENATE(${a},${b},${c})`, X)]).toEqual([a, b, c, chain]);
        }
  });

  test('each argument is read, in order of the text', () => {
    expect(evalAt('CONCATENATE(B1,"a",A1)', X).events).toEqual(['B1', 'A1']);
    expect(evalAt('B1&A1', X).events).toEqual(['B1', 'A1']);
  });
});

describe('parameter kinds (18.17.2.4, design D4)', () => {
  const cells: Record<string, MemoryCell> = { A1: 'x', A2: 'yy', A3: 'zzz' };

  test('a text argument takes one value', () => {
    expect(value('LEFT(A1:A3,1)', cells)).toBe('"y"');
    expect(value('CONCATENATE(A1:A3)', cells)).toBe('"yy"');
    expect(value('A1:A3&"!"', cells)).toBe('"yy!"');
    expect(value('SUM(LEN(A1:A3))', cells)).toBe('outside-subset array-operation');
  });
});

describe('the table (design D5)', () => {
  test('arguments: counts and empty arguments', () => {
    expect(value('LEFT()')).toBe('function-not-calculated LEFT');
    expect(value('LEFT("a",1,2)')).toBe('function-not-calculated LEFT');
    expect(value('LEFT("a",)')).toBe('function-not-calculated LEFT');
    expect(value('MID("a",1)')).toBe('function-not-calculated MID');
    expect(value('LEN()')).toBe('function-not-calculated LEN');
    expect(value('CONCATENATE()')).toBe('function-not-calculated CONCATENATE');
    expect(value('CONCATENATE("a",)')).toBe('function-not-calculated CONCATENATE');
  });
});

describe('the steps and the text of each function (design D6)', () => {
  test('one step for each node, cell read, and code unit read or written', () => {
    // [formula, value, steps, text code units of the result]
    const cases: [string, string, number, number][] = [
      ['"a"&"b"', '"ab"', 5, 2], // 3 nodes, 2 written
      ['12&"a"', '"12a"', 8, 3], // 3 nodes, 2 digits written, 3 written
      ['CONCATENATE("a",1,"b")', '"a1b"', 8, 3], // 4 nodes, 1 digit, 3 written once
      ['CONCATENATE("ab")', '"ab"', 4, 2], // 2 nodes, 2 written
      ['"a"&"b"&"c"', '"abc"', 10, 3], // 5 nodes, 2 then 3 written
      ['LEN("abc")', '3', 2, 0], // 2 nodes: no code unit read
      ['LEN(12345)', '5', 7, 0], // 2 nodes, 5 digits written
      ['LEFT("abcdef",2)', '"ab"', 5, 2], // 3 nodes, 2 written
      ['LEFT("abc",1E+300)', '"abc"', 6, 3], // 3 nodes, 3 written
      ['LEFT("abc","2")', '"ab"', 6, 2], // 3 nodes, 1 read to convert "2", 2 written
      ['RIGHT("abcdef",2)', '"ef"', 5, 2], // 3 nodes, 2 written
      ['MID("abcdef",3,2)', '"cd"', 6, 2], // 4 nodes, 2 written
      ['MID("abc",5,1)', '""', 4, 0], // 4 nodes, nothing written
      ['UPPER("abC")', '"ABC"', 8, 3], // 2 nodes, 3 read, 3 written
      ['UPPER("\u00e9")', 'text-locale', 3, 0], // 2 nodes, 1 read
      ['TRIM("  a  b  ")', '"a b"', 13, 3], // 2 nodes, 8 read, 3 written
      ['"x"&A1', '"xyz"', 7, 3], // 3 nodes, 1 cell read, 3 written
    ];
    for (const [text, v, steps, units] of cases) {
      const run = evalAt(text, { A1: 'yz' });
      expect({ text, value: run.value, steps: run.steps, units: run.text }).toEqual({
        text,
        value: v,
        steps,
        units,
      });
    }
  });

  test('the write counts before the concatenation; the exact cap passes', () => {
    const cells = { A1: 'x'.repeat(100) };
    // 3 nodes, 2 cell reads, then 200 code units written.
    expect(evalAt('A1&A1', cells, { maxRunSteps: 205 }).value).toBe(`"${'x'.repeat(200)}"`);
    expect(evalAt('A1&A1', cells, { maxRunSteps: 204 }).value).toBe('limit');
    expect(evalAt('"a"&"b"', {}, { maxRunSteps: 5 }).value).toBe('"ab"');
    expect(evalAt('"a"&"b"', {}, { maxRunSteps: 4 }).value).toBe('limit');
    expect(evalAt('UPPER("abC")', {}, { maxRunSteps: 8 }).value).toBe('"ABC"');
    expect(evalAt('UPPER("abC")', {}, { maxRunSteps: 7 }).value).toBe('limit');
  });

  test('each digit, sign and kept word fits before writing it', () => {
    for (const n of [0, -0, 1, 9, 10, 99, 100, 99999999999999, 100000000000000, 999999999999999]) {
      for (const signed of [n, -n]) {
        const digits = String(signed).length;
        const cells = { A1: signed };
        expect(evalAt('LEN(A1)', cells, { maxRunSteps: 3 + digits }).value).toBe(String(digits));
        expect(evalAt('LEN(A1)', cells, { maxRunSteps: 2 + digits }).value).toBe('limit');
      }
    }
    for (const count of [0, 1, 255, 256, 257, 512, 513]) {
      const words = Array<string>(count).fill('a\tb');
      const original = '  ' + words.join('    ') + ' ';
      const result = words.join(' ');
      const cap = 3 + original.length + result.length;
      expect(evalAt('TRIM(A1)', { A1: original }, { maxRunSteps: cap }).value).toBe(
        JSON.stringify(result)
      );
      expect(evalAt('TRIM(A1)', { A1: original }, { maxRunSteps: cap - 1 }).value).toBe('limit');
    }
  });

  test('the text of the result counts against the text cap', () => {
    expect(evalAt('"a"&"b"', {}, { maxTextCodeUnits: 2 }).value).toBe('"ab"');
    expect(evalAt('"a"&"b"', {}, { maxTextCodeUnits: 1 }).value).toBe('limit');
    expect(evalAt('LEN("abc")', {}, { maxTextCodeUnits: 1 }).value).toBe('3');
  });
});
