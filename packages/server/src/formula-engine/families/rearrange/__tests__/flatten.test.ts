/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// TOCOL, TOROW, WRAPROWS and WRAPCOLS: exact arrays, the modes, steps, and refusals.
import { describe, expect, test } from 'bun:test';
import type { MemoryCell } from '../../../__tests__/memory-source';
import { across, array, arrayR } from './rearrange-eval';

/** A1:C2 = 1, (no cell), 3 / #DIV/0!, "e", 6. */
const GRID: Record<string, MemoryCell> = {
  ...across(1, [1, undefined, 3]),
  ...across(2, [{ error: '#DIV/0!' }, 'e', 6]),
};

describe('TOCOL and TOROW', () => {
  test('row by row or column by column, with every value kept', () => {
    expect(array('TOCOL(A1:C2)', GRID)).toBe('{1;0;3;#DIV/0!;"e";6}');
    expect(array('TOROW(A1:C2)', GRID)).toBe('{1,0,3,#DIV/0!,"e",6}');
    expect(array('TOCOL(A1:C2,0,TRUE)', GRID)).toBe('{1;#DIV/0!;0;"e";3;6}');
    expect(array('TOROW({1,2;3,4},0,1)')).toBe('{1,3,2,4}');
    expect(array('TOCOL({1,2;3,4},0,FALSE)')).toBe('{1;2;3;4}');
    expect(array('TOCOL(5)')).toBe('{5}');
  });

  test('ignore 1 leaves out cells with no value, 2 errors, 3 both', () => {
    expect(array('TOCOL(A1:C2,1)', GRID)).toBe('{1;3;#DIV/0!;"e";6}');
    expect(array('TOCOL(A1:C2,2)', GRID)).toBe('{1;0;3;"e";6}');
    expect(array('TOROW(A1:C2,3)', GRID)).toBe('{1,3,"e",6}');
    expect(array('TOROW(A1:C2,3,TRUE)', GRID)).toBe('{1,"e",3,6}');
    // A cell that holds "" has a value.
    expect(array('TOCOL(A1:A2,1)', { A1: '', A2: 2 })).toBe('{"";2}');
    expect(array('TOCOL(A1:C2,"1")', GRID)).toBe('{1;3;#DIV/0!;"e";6}');
    expect(array('TOCOL(A1:C2,1.9)', GRID)).toBe('{1;3;#DIV/0!;"e";6}');
  });

  test('another mode, a result with no value, and a text flag are refused', () => {
    expect(array('TOCOL(A1:C2,4)', GRID)).toBe('function-not-calculated TOCOL');
    expect(array('TOCOL(A1:C2,-1)', GRID)).toBe('function-not-calculated TOCOL');
    expect(array('TOCOL(Z1:Z9,1)', GRID)).toBe('function-not-calculated TOCOL');
    expect(array('TOROW({#N/A,#N/A},2)')).toBe('function-not-calculated TOROW');
    expect(array('TOCOL(A1:C2,0,"yes")', GRID)).toBe('text-conversion');
    expect(array('TOCOL(A1:C2,,TRUE)', GRID)).toBe('{1;#DIV/0!;0;"e";3;6}');
    expect(array('TOCOL(#N/A)')).toBe('#N/A');
  });

  test('the read and the result count their items first', () => {
    // TOCOL and the range: 2 nodes. 6 items read into a block, 1 area and 5 cells, then a
    // result of 6 items.
    expect(arrayR('TOCOL(A1:C2)', GRID).steps).toBe(2 + 6 + 1 + 5 + 6);
    expect(arrayR('TOCOL(A1:C2)', GRID).reads).toEqual(['A1:C2']);
    expect(arrayR('TOCOL(A:Z)', GRID)).toMatchObject({ value: 'limit', reads: [] });
  });
});

describe('WRAPROWS and WRAPCOLS', () => {
  test('a line in rows or columns of the count, with the pad at the end', () => {
    expect(array('WRAPROWS({1,2,3,4},2)')).toBe('{1,2;3,4}');
    expect(array('WRAPCOLS({1,2,3,4},2)')).toBe('{1,3;2,4}');
    expect(array('WRAPROWS({1,2,3,4,5},2,0)')).toBe('{1,2;3,4;5,0}');
    expect(array('WRAPCOLS({1,2,3,4,5},2,"-")')).toBe('{1,3,5;2,4,"-"}');
    expect(array('WRAPROWS({1;2;3},3)')).toBe('{1,2,3}');
    expect(array('WRAPCOLS({1;2;3},1)')).toBe('{1,2,3}');
    expect(array('WRAPROWS(A1:C1,2,"p")', GRID)).toBe('{1,0;3,"p"}');
    expect(array('WRAPROWS(7,1)')).toBe('{7}');
    // No short line: the pad is not used.
    expect(array('WRAPROWS({1,2,3,4},2,#N/A)')).toBe('{1,2;3,4}');
  });

  test('a vector needs a positive count and a short line defaults to #N/A', () => {
    const NOT = 'function-not-calculated WRAPROWS';
    expect(array('WRAPROWS(A1:C2,2,0)', GRID)).toBe(NOT);
    expect(array('WRAPROWS({1,2,3},0)')).toBe(NOT);
    expect(array('WRAPROWS({1,2,3},4,0)')).toBe('{1,2,3}');
    expect(array('WRAPROWS({1,2,3},2)')).toBe('{1,2;3,#N/A}');
    expect(array('WRAPROWS({1,2,3},2,#N/A)')).toBe('{1,2;3,#N/A}');
    expect(array('WRAPROWS({1,2,3},2,Z9)')).toBe(NOT);
    expect(array('WRAPCOLS({1,2,3},2)')).toBe('{1,3;2,#N/A}');
    expect(array('WRAPROWS({1,2,3},"x")')).toBe('#VALUE!');
  });

  test('the read and the result count their items first', () => {
    // WRAPROWS, the constant, the count: 3 nodes and 4 items of the constant. Then 4 items of
    // the line, 4 items read into it (one step each, as a reference cell), and 4 of the result.
    expect(arrayR('WRAPROWS({1,2,3,4},2)').steps).toBe(3 + 4 + 4 + 4 + 4);
    expect(arrayR('WRAPROWS(A:A,1024)', GRID)).toMatchObject({ value: 'limit', reads: [] });
    // The work limit also applies when the final line needs padding.
    expect(arrayR('WRAPROWS(A:A,1000)', GRID)).toMatchObject({
      value: 'limit',
      reads: [],
      steps: 3,
    });
  });
});
