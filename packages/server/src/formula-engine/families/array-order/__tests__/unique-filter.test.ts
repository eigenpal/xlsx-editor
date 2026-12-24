/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// UNIQUE and FILTER through the connected functions of an evaluation, read through SUM and
// INDEX. Each case whose result the family cannot derive is refused with the function name.
import { describe, expect, test } from 'bun:test';
import { down, evalA, items, shape, value } from './order-eval';

const NOT_U = 'function-not-calculated UNIQUE';
const NOT_F = 'function-not-calculated FILTER';

describe('UNIQUE', () => {
  test('keeps the first place of each distinct row', () => {
    expect(items('UNIQUE({1;2;1;3;2})', 3, 1)).toEqual([['1'], ['2'], ['3']]);
    expect(shape('UNIQUE({1;2;1;3;2})', 3, 1)).toEqual(['#REF!', '#REF!']);
    expect(items('UNIQUE({1;2;1;3;2},,TRUE)', 1, 1)).toEqual([['3']]);
    expect(value('SUM(UNIQUE({1;2;1;3;2}))')).toBe('6');
  });

  test('compares whole rows, or whole columns with by_col', () => {
    expect(items('UNIQUE({1,2;1,3;1,2})', 2, 2)).toEqual([
      ['1', '2'],
      ['1', '3'],
    ]);
    expect(items('UNIQUE({1,2,1;5,6,5},TRUE)', 2, 2)).toEqual([
      ['1', '2'],
      ['5', '6'],
    ]);
  });

  test('equal as = compares: ASCII case folds, types never meet', () => {
    expect(items('UNIQUE({"a";"A";"b"})', 2, 1)).toEqual([['"a"'], ['"b"']]);
    expect(items('UNIQUE({1;"1";TRUE;1})', 3, 1)).toEqual([['1'], ['"1"'], ['TRUE']]);
    expect(value('SUM(UNIQUE({"é";"e"}))')).toBe('text-locale');
  });

  test('an error, a cell with no value, or no remaining row is refused', () => {
    expect(value('SUM(UNIQUE(A1:A3))', { A1: 1, A2: { error: '#N/A' }, A3: 1 })).toBe(NOT_U);
    expect(value('SUM(UNIQUE(A1:A3))', { A1: 1, A3: 1 })).toBe(NOT_U);
    expect(value('SUM(UNIQUE({1;1},,TRUE))')).toBe(NOT_U);
    expect(value('SUM(UNIQUE({1;2},"x"))')).toBe('text-conversion');
    expect(value('SUM(UNIQUE({1;2},{1,0}))')).toBe(NOT_U);
    expect(evalA('UNIQUE(A1:A3)', { A1: 1 }).reads).toEqual([]);
  });
});

describe('FILTER', () => {
  const DATA = { ...down('A', [10, 20, 30, 40]), ...down('B', [true, false, 1, 0]) };

  test('keeps the rows whose include value is true, in order', () => {
    expect(items('FILTER(A1:A4,B1:B4)', 2, 1, DATA)).toEqual([['10'], ['30']]);
    expect(shape('FILTER(A1:A4,B1:B4)', 2, 1, DATA)).toEqual(['#REF!', '#REF!']);
    expect(value('SUM(_xlfn._xlws.FILTER(A1:A4,B1:B4))', DATA)).toBe('40');
    expect(items('FILTER({1,2,3;4,5,6},{TRUE,FALSE,TRUE})', 2, 2)).toEqual([
      ['1', '3'],
      ['4', '6'],
    ]);
  });

  test('an include cell with no value is false; a data cell with no value is 0', () => {
    expect(items('FILTER(A1:A3,B1:B3)', 1, 1, { A1: 1, A2: 2, A3: 3, B2: true })).toEqual([['2']]);
    expect(items('FILTER(A1:A2,B1:B2)', 2, 1, { A2: 5, B1: true, B2: true })).toEqual([
      ['0'],
      ['5'],
    ]);
  });

  test('reads if_empty only when no row is kept', () => {
    const cells = { ...DATA, C1: { f: 'X()' } };
    const kept = evalA('SUM(FILTER(A1:A4,B1:B4,C1))', cells);
    expect(kept.value).toBe('40');
    expect(kept.events).toEqual([]);
    const none = { ...cells, ...down('B', [0, 0, 0, 0]) };
    expect(evalA('SUM(FILTER(A1:A4,B1:B4,C1))', none).events).toEqual(['C1']);
    expect(value('INDEX(FILTER(A1:A4,B1:B4,"none"),1,1)', none)).toBe('"none"');
    expect(items('FILTER(A1:A4,B1:B4,{7,8})', 1, 2, none)).toEqual([['7', '8']]);
    expect(value('SUM(FILTER(A1:A4,B1:B4))', none)).toBe(NOT_F);
    expect(value('SUM(FILTER(A1:A4,B1:B4,D1))', none)).toBe(NOT_F);
  });

  test('an include of another shape, an error or a text is refused', () => {
    expect(value('SUM(FILTER(A1:A4,B1:B3))', DATA)).toBe(NOT_F);
    expect(value('SUM(FILTER(A1:A4,{1,0,1,0}))', DATA)).toBe(NOT_F);
    expect(value('SUM(FILTER(A1:A2,B1:B2))', { A1: 1, A2: 2, B1: { error: '#N/A' } })).toBe(NOT_F);
    expect(value('SUM(FILTER(A1:A2,B1:B2))', { A1: 1, A2: 2, B1: 'yes' })).toBe('text-conversion');
    expect(value('SUM(FILTER(#N/A,TRUE))')).toBe('#N/A');
    expect(value('SUM(FILTER(A1:A4,B1:B4,))', DATA)).toBe(NOT_F);
    expect(evalA('FILTER(A1:A4,B1:B4)', DATA).reads).toEqual([]);
  });
});
