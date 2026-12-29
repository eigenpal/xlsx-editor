/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// SORT and SORTBY through the connected functions of an evaluation. The arrays reach the formula
// through SUM (18.17.7.306) and INDEX (18.17.7.166), which take several values. Each case whose
// result the family cannot derive is refused with the function name.
import { describe, expect, test } from 'bun:test';
import { entries } from '../index';
import { SORT, SORTBY } from '../sort';
import { down, evalA, items, shape, value } from './order-eval';

const NOT = 'function-not-calculated SORT';
const NOT_BY = 'function-not-calculated SORTBY';

/** A1:B4: names in A, numbers in B. */
const TABLE = { ...down('A', ['x', 'y', 'z', 'w']), ...down('B', [3, 1, 4, 2]) };

describe('the entries', () => {
  test('register each handler once across the accepted spellings', () => {
    expect([...entries().keys()]).toEqual(['SORT', 'SORTBY', 'UNIQUE', 'FILTER', 'TRIMRANGE']);
    expect(entries().get('SORT')).toBe(SORT);
    expect([SORT.min, SORT.max, SORT.empty, SORTBY.min, SORTBY.max, SORTBY.empty]).toEqual([
      1, 4, 1, 2, 255, 2,
    ]);
    for (const entry of entries().values()) expect(entry.kind(0)).toBe('many');
  });

  test('where one value is expected, a call is refused and reads nothing', () => {
    for (const text of ['SORT(B1:B4)', 'SORTBY(A1:A4,B1:B4)', '_xlfn._xlws.SORT(B1:B4)']) {
      const r = evalA(text, TABLE);
      expect(r.value).toBe(text.startsWith('SORTBY') ? NOT_BY : NOT);
      expect(r.reads).toEqual([]);
    }
  });
});

describe('SORT', () => {
  test('sorts a column ascending, and descending with -1', () => {
    expect(items('SORT(B1:B4)', 4, 1, TABLE)).toEqual([['1'], ['2'], ['3'], ['4']]);
    expect(shape('SORT(B1:B4)', 4, 1, TABLE)).toEqual(['#REF!', '#REF!']);
    expect(items('SORT(B1:B4,,-1)', 4, 1, TABLE)).toEqual([['4'], ['3'], ['2'], ['1']]);
    expect(value('SUM(SORT(B1:B4))', TABLE)).toBe('10');
    expect(value('INDEX(_xlfn._xlws.SORT(B1:B4,1,-1),1,1)', TABLE)).toBe('4');
  });

  test('moves whole rows by the key position', () => {
    expect(items('SORT(A1:B4,2)', 4, 2, TABLE)).toEqual([
      ['"y"', '1'],
      ['"w"', '2'],
      ['"x"', '3'],
      ['"z"', '4'],
    ]);
    expect(items('SORT(A1:B4,1,-1)', 2, 2, TABLE)).toEqual([
      ['"z"', '4'],
      ['"y"', '1'],
    ]);
  });

  test('sorts columns by a row with by_col', () => {
    expect(items('SORT({3,1,2;"c","a","b"},1,1,TRUE)', 2, 3)).toEqual([
      ['1', '2', '3'],
      ['"a"', '"b"', '"c"'],
    ]);
    expect(items('SORT({3,1,2;"c","a","b"},2,-1,1)', 1, 3)).toEqual([['3', '2', '1']]);
  });

  test('orders numbers, then texts, then logical values (18.17.2.2)', () => {
    expect(items('SORT({"b",TRUE,2,"a",FALSE,-1},,,TRUE)', 1, 6)).toEqual([
      ['-1', '2', '"a"', '"b"', 'FALSE', 'TRUE'],
    ]);
    expect(items('SORT({"b",TRUE,2,"a",FALSE,-1},,-1,TRUE)', 1, 6)).toEqual([
      ['TRUE', 'FALSE', '"b"', '"a"', '2', '-1'],
    ]);
  });

  test('equal keys keep input order across rows and columns', () => {
    expect(items('SORT({2;1;2})', 3, 1)).toEqual([['1'], ['2'], ['2']]);
    expect(items('SORT({"a";"A"})', 2, 1)).toEqual([['"a"'], ['"A"']]);
    expect(items('SORT({1,"p";1,"q"})', 2, 2)).toEqual([
      ['1', '"p"'],
      ['1', '"q"'],
    ]);
    expect(items('SORT({1,2,1;7,8,9},1,-1,TRUE)', 2, 3)).toEqual([
      ['2', '1', '1'],
      ['8', '7', '9'],
    ]);
    expect(items('SORT({1,"p";1,"q"},2,-1)', 2, 2)).toEqual([
      ['1', '"q"'],
      ['1', '"p"'],
    ]);
  });

  test('keys with an error, no value or locale text are refused; other values pass', () => {
    expect(value('SUM(SORT(B1:B3))', { B1: 2, B2: { error: '#N/A' }, B3: 1 })).toBe(NOT);
    expect(value('SUM(SORT(B1:B3))', { B1: 2, B3: 1 })).toBe(NOT);
    expect(value('SUM(SORT({"é";"e"}))')).toBe('text-locale');
    expect(value('SUM(SORT({"a-b";"c"}))')).toBe('text-locale');
    const cells = { A1: 2, B1: { error: '#DIV/0!' as const }, A2: 1 };
    expect(items('SORT(A1:B2)', 2, 2, cells)).toEqual([
      ['1', '0'],
      ['2', '#DIV/0!'],
    ]);
  });

  test('one value is a 1x1 array (18.17.2.4); an error argument stops the call', () => {
    expect(value('SUM(SORT(5))')).toBe('5');
    expect(value('SUM(SORT(#N/A))')).toBe('#N/A');
    expect(value('SUM(SORT(B1:B4,#DIV/0!))', TABLE)).toBe('#DIV/0!');
  });

  test('options out of their modes are refused, never approximated', () => {
    for (const text of [
      'SUM(SORT(A1:B4,0))',
      'SUM(SORT(A1:B4,3))',
      'SUM(SORT(A1:B4,1.5))',
      'SUM(SORT(A1:B4,"1"))',
      'SUM(SORT(A1:B4,TRUE))',
      'SUM(SORT(A1:B4,{1,2}))',
      'SUM(SORT(A1:B4,B1:B2))',
      'SUM(SORT(A1:B4,1,2))',
      'SUM(SORT(A1:B4,1,0))',
      'SUM(SORT(A1:B4,1,{1,-1}))',
      'SUM(SORT((A1:A2,B1:B2)))',
    ])
      expect(value(text, TABLE)).toBe(NOT);
    expect(value('SUM(SORT(A1:B4,1,1,"x"))', TABLE)).toBe('text-conversion');
    // A one-cell reference is one option value.
    expect(value('INDEX(SORT(A1:B4,C1),1,1)', { ...TABLE, C1: 2 })).toBe('"y"');
  });
});

describe('SORTBY', () => {
  test('sorts rows by a column, and columns by a row', () => {
    expect(items('SORTBY(A1:A4,B1:B4)', 4, 1, TABLE)).toEqual([['"y"'], ['"w"'], ['"x"'], ['"z"']]);
    expect(items('SORTBY(A1:A4,B1:B4,-1)', 4, 1, TABLE)).toEqual([
      ['"z"'],
      ['"x"'],
      ['"w"'],
      ['"y"'],
    ]);
    expect(items('SORTBY({"c","a","b"},{3,1,2})', 1, 3)).toEqual([['"a"', '"b"', '"c"']]);
  });

  test('a later key orders the lines whose earlier keys are equal', () => {
    const cells = {
      ...down('A', ['p', 'q', 'r']),
      ...down('B', [1, 1, 0]),
      ...down('C', [5, 9, 7]),
    };
    expect(items('SORTBY(A1:A3,B1:B3,1,C1:C3,-1)', 3, 1, cells)).toEqual([
      ['"r"'],
      ['"q"'],
      ['"p"'],
    ]);
    expect(items('SORTBY(A1:A3,B1:B3)', 3, 1, cells)).toEqual([['"r"'], ['"p"'], ['"q"']]);
    expect(items('SORTBY(A1:A3,B1:B3,-1,B1:B3)', 3, 1, cells)).toEqual([['"p"'], ['"q"'], ['"r"']]);
    // An empty order is the default.
    expect(items('SORTBY(A1:A3,B1:B3,,C1:C3)', 3, 1, cells)).toEqual([['"r"'], ['"p"'], ['"q"']]);
  });

  test('a key of another shape, an omitted key or a bad order is refused', () => {
    for (const text of [
      'SUM(SORTBY(A1:A4,B1:B3))',
      'SUM(SORTBY(A1:A4,{1,2,3,4}))',
      'SUM(SORTBY(A1:B4,B1:B4,1,{1,2}))',
      'SUM(SORTBY(A1:A4,B1:B4,1,,1))',
      'SUM(SORTBY(A1:A4,B1:B4,3))',
    ])
      expect(value(text, TABLE)).toBe(NOT_BY);
    expect(value('SUM(SORTBY(B1:B2,A1:A2))', { A1: { error: '#N/A' }, A2: 1, B1: 1, B2: 2 })).toBe(
      NOT_BY
    );
  });
});
