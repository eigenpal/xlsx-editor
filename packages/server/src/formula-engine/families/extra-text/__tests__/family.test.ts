/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The extra text family as a whole: its entries, its options, and the control that each name
// stays `function-not-calculated` for a caller that does not pass the entries.
import { describe, expect, test } from 'bun:test';
import { value as plain } from '../../../__tests__/function-eval';
import { MANY } from '../../../functions/table';
import { entries as textEntries } from '../../text/index';
import { entries, type TextLocale } from '../index';
import { evalX, value } from './extra-eval';

const NAMES = [
  'CONCAT',
  'TEXTJOIN',
  'TEXTBEFORE',
  'TEXTAFTER',
  'TEXTSPLIT',
  'UNICHAR',
  'UNICODE',
  'VALUETOTEXT',
  'ARRAYTOTEXT',
  'NUMBERVALUE',
];

/** A call of each name that the family calculates when it has the entries. */
const CALLS: Readonly<Record<string, readonly [string, string]>> = {
  CONCAT: ['CONCAT("a","b")', '"ab"'],
  TEXTJOIN: ['TEXTJOIN("-",TRUE,"a","b")', '"a-b"'],
  TEXTBEFORE: ['TEXTBEFORE("a-b","-")', '"a"'],
  TEXTAFTER: ['TEXTAFTER("a-b","-")', '"b"'],
  TEXTSPLIT: ['INDEX(TEXTSPLIT("a-b","-"),1,2)', '"b"'],
  UNICHAR: ['UNICHAR(97)', '"a"'],
  UNICODE: ['UNICODE("a")', '97'],
  VALUETOTEXT: ['VALUETOTEXT("a",1)', JSON.stringify('"a"')],
  ARRAYTOTEXT: ['ARRAYTOTEXT({1,2})', 'text-locale'],
  NUMBERVALUE: ['NUMBERVALUE("12")', '12'],
};

describe('the extra text family', () => {
  test('holds the ten names, each with parameters of several values', () => {
    const map = entries();
    expect([...map.keys()]).toEqual(NAMES);
    const shapes = Object.fromEntries(
      [...map].map(([name, e]) => [name, [e.min, e.max, e.empty ?? null]])
    );
    expect(shapes).toEqual({
      CONCAT: [1, Number.POSITIVE_INFINITY, null],
      TEXTJOIN: [3, Number.POSITIVE_INFINITY, null],
      TEXTBEFORE: [2, 6, 2],
      TEXTAFTER: [2, 6, 2],
      TEXTSPLIT: [2, 6, 2],
      UNICHAR: [1, 1, null],
      UNICODE: [1, 1, null],
      VALUETOTEXT: [1, 2, 1],
      ARRAYTOTEXT: [1, 2, 1],
      NUMBERVALUE: [1, 3, null],
    });
    for (const e of map.values()) for (let i = 0; i < 6; i += 1) expect(e.kind(i)).toBe(MANY());
  });

  test('calculates each name, also with the _xlfn. prefix and in lower case', () => {
    for (const name of NAMES) {
      const [call, expected] = CALLS[name]!;
      expect(value(call)).toBe(expected);
      expect(value(call.replace(name, `_xlfn.${name}`))).toBe(expected);
      expect(value(call.replace(name, name.toLowerCase()))).toBe(expected);
    }
  });

  test('control: without the entries each name stays not calculated', () => {
    for (const name of NAMES) {
      const [call] = CALLS[name]!;
      expect(plain(call)).toContain(`function-not-calculated`);
      expect(plain(`${name}("a")`)).toBe(`function-not-calculated ${name}`);
    }
  });

  test('control: the scalar text family does not hold these names', () => {
    const text = textEntries({});
    for (const name of NAMES) expect(text.has(name)).toBe(false);
  });

  test('a call with the wrong count of arguments is not calculated', () => {
    expect(value('UNICHAR(1,2)').startsWith('function-not-calculated')).toBe(true);
    expect(value('TEXTBEFORE("a")').startsWith('function-not-calculated')).toBe(true);
    expect(value('TEXTSPLIT("a",",",";",1,0,"p",1)').startsWith('function-not-calculated')).toBe(
      true
    );
    expect(value('NUMBERVALUE("1",".",",",1)').startsWith('function-not-calculated')).toBe(true);
  });

  test('a locale that is not bounded throws', () => {
    const bad = { decimal: '..', group: ',' } as unknown as TextLocale;
    expect(() => entries({ locale: bad })).toThrow(TypeError);
  });

  test('a cap inside a call gives the limit and no result', () => {
    const got = evalX('CONCAT(A1,A1,A1)', {
      cells: { A1: 'a'.padEnd(2000, 'b') },
      limits: { maxTextCodeUnits: 5000 },
    });
    expect(got.value).toBe('limit');
  });
});
