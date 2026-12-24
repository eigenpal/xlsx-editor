/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// CONCAT and TEXTJOIN of the extra text family. The expected values are the readings that the
// family states (`join.ts`): no subclause of ECMA-376 defines these names, so each case pins the
// stated behavior, its refusals and its bounds.
import { describe, expect, test } from 'bun:test';
import type { MemoryCell } from '../../../__tests__/memory-source';
import { across, evalX, run, value } from './extra-eval';

const NOT_CONCAT = 'function-not-calculated CONCAT';
const NOT_JOIN = 'function-not-calculated TEXTJOIN';

/** A1:C2 = "a", (no cell), "c" / 1, 2, 3. */
const GRID: Record<string, MemoryCell> = {
  ...across(1, ['a', undefined, 'c']),
  ...across(2, [1, 2, 3]),
};

describe('CONCAT', () => {
  test('joins each argument and each value of a range, row by row, with no delimiter', () => {
    expect(value('CONCAT("a",1,"b")')).toBe('"a1b"');
    expect(value('_xlfn.CONCAT("x","y")')).toBe('"xy"');
    expect(value('CONCAT(A1:C2)', GRID)).toBe('"ac123"');
    expect(value('CONCAT({"p","q";"r","s"})')).toBe('"pqrs"');
    expect(value('CONCAT(A1:A2,C1:C2)', GRID)).toBe('"a1c3"');
    expect(value('CONCAT(B1)', GRID)).toBe('""');
    expect(value('CONCAT(-12)')).toBe('"-12"');
  });

  test('reads only the cells that exist, and records each area', () => {
    const got = evalX('CONCAT(A1:C2)', { cells: GRID });
    expect(got.reads).toEqual(['A1:C2']);
    expect(got.steps).toBe(16);
    // A whole column with one cell is one sparse read, not a read of each row.
    const column = evalX('CONCAT(A:A)', { cells: { A7: 'z' } });
    expect(column.value).toBe('"z"');
    expect(column.steps).toBeLessThan(10);
  });

  test('converts each value by design D3, and stops at the first stop in reading order', () => {
    expect(value('CONCAT(1.5)')).toBe('text-conversion');
    expect(value('CONCAT(TRUE)')).toBe('text-conversion');
    expect(value('CONCAT({1,TRUE})')).toBe('text-conversion');
    expect(value('CONCAT("a",#N/A,1.5)')).toBe('#N/A');
    expect(value('CONCAT("a",1.5,#N/A)')).toBe('text-conversion');
    expect(value('CONCAT(A1:B1)', { A1: { error: '#DIV/0!' }, B1: 1.5 })).toBe('#DIV/0!');
  });

  test('a formula input stops the call where the read reaches it', () => {
    const got = evalX('CONCAT(A1:A3,X1)', { cells: { A1: 'a', A2: { f: 'NOW()' }, A3: 'c' } });
    expect(got.value).toBe('input-not-calculated A2');
    expect(got.events).toEqual(['A2']);
  });

  test('a result above 32767 code units is not calculated, and nothing is written', () => {
    const half = run('a', 16384);
    expect(value('CONCAT(A1,A2)', { A1: half, A2: run('b', 16383) })).toBe(
      `"${half}${run('b', 16383)}"`
    );
    const got = evalX('CONCAT(A1,A2,A3)', { cells: { A1: half, A2: half, A3: '#' } });
    expect(got.value).toBe(NOT_CONCAT);
    expect(got.text).toBe(0);
  });

  test('a run of the step cap ends with the limit', () => {
    const cells = { A1: run('a', 3000) };
    expect(evalX('CONCAT(A1,A1)', { cells, limits: { maxRunSteps: 7000 } }).value).toBe(
      `"${run('a', 6000)}"`
    );
    expect(evalX('CONCAT(A1,A1)', { cells, limits: { maxRunSteps: 5000 } }).value).toBe('limit');
  });
});

describe('TEXTJOIN', () => {
  test('puts the delimiter between the items', () => {
    expect(value('TEXTJOIN("-",TRUE,"a","b","c")')).toBe('"a-b-c"');
    expect(value('_xlfn.TEXTJOIN(", ",FALSE,{1,2;3,4})')).toBe('"1, 2, 3, 4"');
    expect(value('TEXTJOIN("",TRUE,"a","b")')).toBe('"ab"');
    expect(value('TEXTJOIN(1,TRUE,"a","b")')).toBe('"a1b"');
  });

  test('ignore_empty TRUE skips empty cells and empty text', () => {
    expect(value('TEXTJOIN("-",TRUE,A1:C2)', GRID)).toBe('"a-c-1-2-3"');
    expect(value('TEXTJOIN("-",TRUE,"a","","b")')).toBe('"a-b"');
    expect(value('TEXTJOIN("-",2,"a","","b")')).toBe('"a-b"');
    expect(value('TEXTJOIN("-",TRUE,A5:A9)', GRID)).toBe('""');
  });

  test('ignore_empty FALSE keeps each empty item, also the cells that do not exist', () => {
    expect(value('TEXTJOIN("-",FALSE,A1:C2)', GRID)).toBe('"a--c-1-2-3"');
    expect(value('TEXTJOIN("-",0,"a","","b")')).toBe('"a--b"');
    expect(value('TEXTJOIN("-",FALSE,A1:C1,A5:A6)', GRID)).toBe('"a--c--"');
    expect(value('TEXTJOIN("-",FALSE,A4:A6)', { A5: 'm' })).toBe('"-m-"');
    expect(value('TEXTJOIN("-",FALSE,A4:A6)', {})).toBe('"--"');
  });

  test('a large area of empty cells is counted, not read or allocated', () => {
    // 1048576 rows of one delimiter each pass 32767 code units: no row is visited.
    const got = evalX('TEXTJOIN(",",FALSE,A:A)', { cells: { A2: 'x' } });
    expect(got.value).toBe(NOT_JOIN);
    expect(got.steps).toBeLessThan(20);
    // An empty delimiter adds nothing, so the same column joins.
    expect(value('TEXTJOIN("",FALSE,A:A)', { A2: 'x', A9: 'y' })).toBe('"xy"');
  });

  test('delimiter and ignore_empty take one value; several cells there are not calculated', () => {
    expect(value('TEXTJOIN({"-","+"},TRUE,"a","b")')).toBe(NOT_JOIN);
    expect(value('TEXTJOIN(A1:B1,TRUE,"a","b")', GRID)).toBe(NOT_JOIN);
    expect(value('TEXTJOIN(",",A2:B2,"a","b")', GRID)).toBe(NOT_JOIN);
    expect(value('TEXTJOIN(C1,TRUE,"a","b")', GRID)).toBe('"acb"');
    expect(value('TEXTJOIN({"+"},TRUE,"a","b")')).toBe('"a+b"');
  });

  test('stops in reading order: delimiter, then ignore_empty, then each item', () => {
    expect(value('TEXTJOIN(#N/A,TRUE,1.5)')).toBe('#N/A');
    expect(value('TEXTJOIN(1.5,#N/A,"a")')).toBe('text-conversion');
    expect(value('TEXTJOIN("-",#REF!,"a")')).toBe('#REF!');
    expect(value('TEXTJOIN("-","x","a")')).toBe('#VALUE!');
    expect(value('TEXTJOIN("-",TRUE,"a",#DIV/0!,TRUE)')).toBe('#DIV/0!');
    expect(value('TEXTJOIN("-",TRUE,"a",TRUE,#DIV/0!)')).toBe('text-conversion');
  });

  test('empty arguments and too few arguments are not calculated', () => {
    expect(value('TEXTJOIN(,TRUE,"a")').startsWith('function-not-calculated')).toBe(true);
    expect(value('TEXTJOIN("-",,"a")').startsWith('function-not-calculated')).toBe(true);
    expect(value('TEXTJOIN("-",TRUE,"a",)').startsWith('function-not-calculated')).toBe(true);
    expect(value('TEXTJOIN("-",TRUE)').startsWith('function-not-calculated')).toBe(true);
    expect(value('CONCAT()').startsWith('function-not-calculated')).toBe(true);
  });

  test('the length bound counts the delimiters', () => {
    const cells = { A1: run('a', 16383), A2: run('b', 16383) };
    expect(value('TEXTJOIN("-",TRUE,A1,A2)', cells)).toBe(
      `"${run('a', 16383)}-${run('b', 16383)}"`
    );
    expect(value('TEXTJOIN("--",TRUE,A1,A2)', cells)).toBe(NOT_JOIN);
  });
});
