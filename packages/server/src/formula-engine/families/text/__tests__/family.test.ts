/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The entries of the scalar text family as the connected functions of `evaluateTree`.
import { describe, expect, test } from 'bun:test';
import { FUNCTIONS } from '../../../functions';
import { entries } from '../index';
import { evalText, value } from './text-eval';

/** The names of the family, without the text group of the engine. */
const CALCULATED = [
  'ASC',
  'CHAR',
  'CLEAN',
  'CODE',
  'DOLLAR',
  'EXACT',
  'FIND',
  'FINDB',
  'FIXED',
  'JIS',
  'LEFTB',
  'LENB',
  'MIDB',
  'PROPER',
  'REPLACE',
  'REPLACEB',
  'REPT',
  'RIGHTB',
  'SEARCH',
  'SEARCHB',
  'SUBSTITUTE',
  'T',
  'TEXT',
  'USDOLLAR',
  'VALUE',
];

describe('the entries', () => {
  test('hold each calculated name once, and no name of the engine', () => {
    const map = entries();
    expect([...map.keys()].sort()).toEqual(CALCULATED);
    for (const name of map.keys()) expect([name, FUNCTIONS.has(name)]).toEqual([name, false]);
  });

  test('keep the bounds of each signature', () => {
    const map = entries();
    const bounds = (name: string) => [map.get(name)!.min, map.get(name)!.max];
    expect(bounds('CHAR')).toEqual([1, 1]);
    expect(bounds('FIND')).toEqual([2, 3]);
    expect(bounds('FIXED')).toEqual([1, 3]);
    expect(bounds('REPLACE')).toEqual([4, 4]);
    expect(bounds('SUBSTITUTE')).toEqual([3, 4]);
    expect(bounds('TEXT')).toEqual([2, 2]);
    expect(value('CHAR()')).toBe('function-not-calculated CHAR');
    expect(value('CHAR(1,2)')).toBe('function-not-calculated CHAR');
    expect(value('REPLACE("a",1,1)')).toBe('function-not-calculated REPLACE');
    expect(value('TEXT(1,)')).toBe('function-not-calculated TEXT');
    expect(value('CODE()')).toBe('function-not-calculated CODE');
  });

  test('leave the text group of the engine as it is', () => {
    expect(value('LEFT("abc",2)&MID("abc",2,1)&UPPER("x")')).toBe('"abbX"');
    expect(value('LEN(TRIM("  a  "))')).toBe('1');
  });

  test('leave the names without evidence uncalculated', () => {
    for (const name of [
      'ARRAYTOTEXT',
      'BAHTTEXT',
      'CONCAT',
      'DBCS',
      'FORMATNUMBER',
      'NUMBERVALUE',
      'TEXTAFTER',
      'TEXTBEFORE',
      'TEXTJOIN',
      'TEXTSPLIT',
      'UNICHAR',
      'UNICODE',
      'VALUETOTEXT',
    ]) {
      const got = value(`${name}("a")`);
      expect(got.startsWith('function-not-calculated')).toBe(true);
    }
    expect(value('BAHTTEXT(1234)')).toBe('function-not-calculated BAHTTEXT');
  });

  test('a name of the family in another case is the same call', () => {
    expect(value('rept("a",2)')).toBe('"aa"');
    expect(value('Exact("a","a")')).toBe('TRUE');
  });

  test('a date system that is not one of 18.17.4.1 throws', () => {
    expect(() => entries({ dateSystem: '1901' as never })).toThrow(TypeError);
  });
});

describe('composition', () => {
  test('family calls take each other and the operators as arguments', () => {
    expect(value('SUBSTITUTE(PROPER(REPT("ab ",2)),"Ab","x",2)')).toBe('"Ab x "');
    expect(value('FIND(CHAR(98),"abc")+CODE(T("A"))')).toBe('67');
    expect(value('TEXT(VALUE("$1,000")/8,"0.00")')).toBe('"125.00"');
    expect(value('EXACT(JIS("a"),CHAR(65345-65280+32))')).toBe('FALSE');
    expect(value('IF(EXACT("a","a"),LENB("abc"),1/0)')).toBe('3');
  });

  test('a stop inside a nested call reaches the result', () => {
    expect(value('LEN(TEXT(1,"?"))')).toBe('function-not-calculated TEXT');
    expect(value('REPT(CHAR(300),2)')).toBe('function-not-calculated CHAR');
    expect(value('REPT(CODE(""),2)')).toBe('#VALUE!');
    expect(value('IFERROR(FIND("z","abc"),0)')).toBe('0');
  });

  test('the step cap stops the whole formula, inside any nesting', () => {
    const steps = 1000;
    const r = evalText('LEN(SUBSTITUTE(REPT("ab",400),"a","xyz"))', {
      limits: { maxRunSteps: steps },
    });
    expect(r.value).toBe('limit');
    expect(r.steps).toBeLessThanOrEqual(steps);
    const ok = evalText('LEN(SUBSTITUTE(REPT("ab",400),"a","xyz"))');
    expect(ok.value).toBe('1600');
  });
});
