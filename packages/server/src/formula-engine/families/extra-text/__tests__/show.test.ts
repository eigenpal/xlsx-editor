/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// VALUETOTEXT and ARRAYTOTEXT of the extra text family. The expected values are the readings that
// the family states (`show.ts`): no subclause of ECMA-376 defines these names. The separators of
// ARRAYTOTEXT come from an explicit profile; the one below is a test profile, not a locale claim.
import { describe, expect, test } from 'bun:test';
import type { MemoryCell } from '../../../__tests__/memory-source';
import { entries } from '../index';
import { checkArrayText, type ArrayTextProfile } from '../show';
import { across, evalX, run, value } from './extra-eval';

const NOT_VALUE = 'function-not-calculated VALUETOTEXT';
const NOT_ARRAY = 'function-not-calculated ARRAYTOTEXT';
const PROFILE: ArrayTextProfile = { concise: ', ', column: ',', row: ';' };

/** The value of ARRAYTOTEXT formula text with the test profile. */
const arr = (text: string, cells: Record<string, MemoryCell> = {}) =>
  evalX(text, { cells, options: { arrayText: PROFILE } }).value;

describe('VALUETOTEXT', () => {
  test('writes a text, and an integer by design D3', () => {
    expect(value('VALUETOTEXT("abc")')).toBe('"abc"');
    expect(value('_xlfn.VALUETOTEXT(12)')).toBe('"12"');
    expect(value('VALUETOTEXT(-7,1)')).toBe('"-7"');
    expect(value('VALUETOTEXT(A1)', { A1: 'x' })).toBe('"x"');
  });

  test('the strict format quotes a text and doubles each quotation mark', () => {
    expect(value('VALUETOTEXT("abc",1)')).toBe(JSON.stringify('"abc"'));
    expect(value('VALUETOTEXT("a""b",1)')).toBe(JSON.stringify('"a""b"'));
    expect(value('VALUETOTEXT("",1)')).toBe(JSON.stringify('""'));
  });

  test('the format is 0 when empty; another number is not calculated', () => {
    expect(value('VALUETOTEXT("a",)')).toBe('"a"');
    expect(value('VALUETOTEXT("a",0)')).toBe('"a"');
    expect(value('VALUETOTEXT("a",2)')).toBe(NOT_VALUE);
    expect(value('VALUETOTEXT("a",0.5)')).toBe(NOT_VALUE);
  });

  test('an error, an empty cell and several cells have no verified text', () => {
    expect(value('VALUETOTEXT(#N/A)')).toBe(NOT_VALUE);
    expect(value('VALUETOTEXT(Z9)')).toBe(NOT_VALUE);
    expect(value('VALUETOTEXT({1,2})')).toBe(NOT_VALUE);
    expect(value('VALUETOTEXT(1.5)')).toBe('text-conversion');
    expect(value('VALUETOTEXT(TRUE,1)')).toBe('text-conversion');
  });

  test('stops: an unsupported value first, then the error of the format', () => {
    expect(value('VALUETOTEXT(1.5,#N/A)')).toBe('text-conversion');
    expect(value('VALUETOTEXT("a",#N/A)')).toBe('#N/A');
    expect(value('VALUETOTEXT(#DIV/0!,#N/A)')).toBe(NOT_VALUE);
    expect(value('VALUETOTEXT("a",{0,1})')).toBe(NOT_VALUE);
  });

  test('a strict text above 32767 code units is not calculated', () => {
    expect(value('VALUETOTEXT(A1,1)', { A1: run('a', 32765) })).toBe(
      JSON.stringify(`"${run('a', 32765)}"`)
    );
    expect(value('VALUETOTEXT(A1,1)', { A1: run('a', 32766) })).toBe(NOT_VALUE);
  });
});

describe('ARRAYTOTEXT', () => {
  test('with no profile, gives text-locale and reads no argument', () => {
    const got = evalX('ARRAYTOTEXT(A1:B2)', { cells: { A1: 1 } });
    expect(got.value).toBe('text-locale');
    expect(got.reads).toEqual([]);
  });

  test('the concise format puts the concise separator between all items, row by row', () => {
    expect(arr('ARRAYTOTEXT({1,2;3,4})')).toBe('"1, 2, 3, 4"');
    expect(arr('_xlfn.ARRAYTOTEXT({"a","b"})')).toBe('"a, b"');
    expect(arr('ARRAYTOTEXT("a")')).toBe('"a"');
    expect(arr('ARRAYTOTEXT(A1:B1)', across(1, ['x', 'y']))).toBe('"x, y"');
  });

  test('the strict format writes braces, rows and columns, and quotes text', () => {
    expect(arr('ARRAYTOTEXT({1,2;3,4},1)')).toBe('"{1,2;3,4}"');
    expect(arr('ARRAYTOTEXT({"a","b""c"},1)')).toBe(JSON.stringify('{"a","b""c"}'));
    expect(arr('ARRAYTOTEXT(A1:B2,1)', { ...across(1, [1, 'p']), ...across(2, [3, 4]) })).toBe(
      JSON.stringify('{1,"p";3,4}')
    );
    expect(arr('ARRAYTOTEXT(7,1)')).toBe('"{7}"');
  });

  test('an empty cell, an error item and a reference of several areas are not calculated', () => {
    expect(arr('ARRAYTOTEXT(A1:C1)', across(1, ['a', undefined, 'c']))).toBe(NOT_ARRAY);
    expect(arr('ARRAYTOTEXT({1,#N/A})')).toBe(NOT_ARRAY);
    expect(arr('ARRAYTOTEXT(#N/A)')).toBe(NOT_ARRAY);
    expect(arr('ARRAYTOTEXT((A1,B1))', across(1, [1, 2]))).toBe(NOT_ARRAY);
    expect(arr('ARRAYTOTEXT({1,2},2)')).toBe(NOT_ARRAY);
    expect(arr('ARRAYTOTEXT({1,1.5})')).toBe('text-conversion');
    expect(arr('ARRAYTOTEXT({1,1.5},#N/A)')).toBe('text-conversion');
    expect(arr('ARRAYTOTEXT({1,2},#N/A)')).toBe('#N/A');
  });

  test('each item of a reference counts one step before the items exist', () => {
    const got = evalX('ARRAYTOTEXT(A:A)', {
      cells: { A1: 1 },
      options: { arrayText: PROFILE },
      limits: { maxRunSteps: 100000 },
    });
    expect(got.value).toBe('limit');
  });

  test('a result above 32767 code units is not calculated', () => {
    const cells = across(1, [run('a', 16383), run('b', 16383)]);
    expect(arr('ARRAYTOTEXT(A1:B1)', cells)).toBe(NOT_ARRAY);
    expect(arr('ARRAYTOTEXT(A1:B1)', across(1, [run('a', 16000), 'b']))).toBe(
      `"${run('a', 16000)}, b"`
    );
  });

  test('a profile that is not bounded throws', () => {
    expect(() => checkArrayText({ ...PROFILE, row: '' })).toThrow(TypeError);
    expect(() => checkArrayText({ ...PROFILE, concise: 'a'.padEnd(9, 'b') })).toThrow(TypeError);
    expect(() => checkArrayText({ ...PROFILE, column: '"' })).toThrow(TypeError);
    expect(() => checkArrayText({ ...PROFILE, column: ';' })).toThrow(TypeError);
    expect(() => entries({ arrayText: { ...PROFILE, row: 5 as never } })).toThrow(TypeError);
  });
});
