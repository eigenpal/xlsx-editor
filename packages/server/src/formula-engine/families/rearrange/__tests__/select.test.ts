/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// CHOOSECOLS, CHOOSEROWS, TAKE and DROP: exact arrays, the cells that each call reads, its steps,
// and the forms that it refuses.
import { describe, expect, test } from 'bun:test';
import type { MemoryCell } from '../../../__tests__/memory-source';
import { across, array, arrayR } from './rearrange-eval';

/** A1:C3 = 1, 2, 3 / 4, 5, 6 / 7, 8, 9. */
const GRID = { ...across(1, [1, 2, 3]), ...across(2, [4, 5, 6]), ...across(3, [7, 8, 9]) };
const X: MemoryCell = { f: 'X()' };

describe('CHOOSECOLS and CHOOSEROWS', () => {
  test('positions from the start and from the end, in order, with repeats', () => {
    expect(array('CHOOSECOLS(A1:C3,1,3)', GRID)).toBe('{1,3;4,6;7,9}');
    expect(array('CHOOSECOLS(A1:C3,-1)', GRID)).toBe('{3;6;9}');
    expect(array('CHOOSECOLS(A1:C3,2,2,-3)', GRID)).toBe('{2,2,1;5,5,4;8,8,7}');
    expect(array('CHOOSEROWS(A1:C3,3,1)', GRID)).toBe('{7,8,9;1,2,3}');
    expect(array('CHOOSEROWS(A1:C3,-2)', GRID)).toBe('{4,5,6}');
    expect(array('CHOOSEROWS({1,2;3,4},2)')).toBe('{3,4}');
    expect(array('CHOOSECOLS(5,1)')).toBe('{5}');
  });

  test('a position takes its integer part and converts by design D3', () => {
    expect(array('CHOOSECOLS(A1:C3,2.9)', GRID)).toBe('{2;5;8}');
    expect(array('CHOOSECOLS(A1:C3,"3")', GRID)).toBe('{3;6;9}');
    expect(array('CHOOSECOLS(A1:C3,TRUE)', GRID)).toBe('{1;4;7}');
    expect(array('CHOOSECOLS(A1:C3,-1.5)', GRID)).toBe('{3;6;9}');
    expect(array('CHOOSECOLS(A1:C3,"x")', GRID)).toBe('#VALUE!');
    expect(array('CHOOSECOLS(A1:C3,1/0)', GRID)).toBe('#DIV/0!');
  });

  test('a position of 0 or past the grid, and several positions in one argument, are refused', () => {
    const NOT = 'function-not-calculated CHOOSECOLS';
    expect(array('CHOOSECOLS(A1:C3,0)', GRID)).toBe(NOT);
    expect(array('CHOOSECOLS(A1:C3,0.5)', GRID)).toBe(NOT);
    expect(array('CHOOSECOLS(A1:C3,4)', GRID)).toBe(NOT);
    expect(array('CHOOSECOLS(A1:C3,-4)', GRID)).toBe(NOT);
    expect(array('CHOOSECOLS(A1:C3,1E300)', GRID)).toBe(NOT);
    expect(array('CHOOSEROWS(A1:C3,1,4)', GRID)).toBe('function-not-calculated CHOOSEROWS');
    expect(array('CHOOSECOLS(A1:C3,{1,2})', GRID)).toBe('outside-subset array-operation');
    expect(array('CHOOSECOLS(A1:C3)', GRID)).toBe(NOT);
    expect(array('CHOOSECOLS((A1:A3,C1:C3),1)', GRID)).toBe(NOT);
  });

  test('a reference reads only the chosen columns or rows', () => {
    expect(arrayR('CHOOSECOLS(A1:C3,3,1)', GRID)).toMatchObject({
      value: '{3,1;6,4;9,7}',
      reads: ['C1:C3', 'A1:A3'],
    });
    expect(arrayR('CHOOSEROWS(A1:C3,2)', GRID).reads).toEqual(['A2:C2']);
    // A formula outside the chosen columns is never reached.
    expect(arrayR('CHOOSECOLS(A1:C3,1)', { ...GRID, B2: X })).toMatchObject({
      value: '{1;4;7}',
      events: [],
    });
    expect(arrayR('CHOOSECOLS(A1:C3,2)', { ...GRID, B2: X })).toMatchObject({
      value: 'input-not-calculated B2',
      events: ['B2'],
    });
  });
});

describe('TAKE and DROP', () => {
  test('counts from the start, from the end, and past the grid', () => {
    expect(array('TAKE(A1:C3,2)', GRID)).toBe('{1,2,3;4,5,6}');
    expect(array('TAKE(A1:C3,-1)', GRID)).toBe('{7,8,9}');
    expect(array('TAKE(A1:C3,2,-2)', GRID)).toBe('{2,3;5,6}');
    expect(array('TAKE(A1:C3,10,10)', GRID)).toBe('{1,2,3;4,5,6;7,8,9}');
    expect(array('TAKE(A1:C3,-1E300,1)', GRID)).toBe('{1;4;7}');
    expect(array('DROP(A1:C3,1)', GRID)).toBe('{4,5,6;7,8,9}');
    expect(array('DROP(A1:C3,-2)', GRID)).toBe('{1,2,3}');
    expect(array('DROP(A1:C3,0,1)', GRID)).toBe('{2,3;5,6;8,9}');
    expect(array('DROP(A1:C3,1,-1)', GRID)).toBe('{4,5;7,8}');
    expect(array('DROP({1,2,3},0,2.7)')).toBe('{3}');
  });

  test('an omitted count keeps its axis and an empty result is refused', () => {
    expect(array('TAKE(A1:C3,0)', GRID)).toBe('function-not-calculated TAKE');
    expect(array('TAKE(A1:C3,1,0)', GRID)).toBe('function-not-calculated TAKE');
    expect(array('DROP(A1:C3,3)', GRID)).toBe('function-not-calculated DROP');
    expect(array('DROP(A1:C3,-5)', GRID)).toBe('function-not-calculated DROP');
    expect(array('DROP(A1:C3,0,3)', GRID)).toBe('function-not-calculated DROP');
    expect(array('TAKE(A1:C3,,2)', GRID)).toBe('{1,2;4,5;7,8}');
    expect(array('TAKE(A1:C3)', GRID)).toBe('function-not-calculated TAKE');
    expect(array('TAKE(A1:C3,1,1,1)', GRID)).toBe('function-not-calculated TAKE');
  });

  test('a reference reads only the area that it keeps; the read and the result count steps', () => {
    expect(arrayR('TAKE(A1:C3,-1,2)', GRID)).toMatchObject({ value: '{7,8}', reads: ['A3:B3'] });
    expect(arrayR('DROP(A:C,1048575)', GRID)).toMatchObject({
      value: '{0,0,0}',
      reads: ['A1048576:C1048576'],
    });
    // TAKE, the range, the count: 3 nodes. 2 items, 1 area, 2 cells read.
    expect(arrayR('TAKE(A1:C3,1,2)', GRID).steps).toBe(3 + 1 + 2 + 1 + 2);
    // A whole column of 1,048,576 items passes the step cap before any read.
    expect(arrayR('TAKE(A:A,1048576)', GRID)).toMatchObject({ value: 'limit', reads: [] });
  });

  test('cells with no value are the number 0; errors and text keep their places', () => {
    const cells = { A1: 'a', C1: { error: '#N/A' } as MemoryCell, B2: true };
    expect(array('TAKE(A1:C2,2)', cells)).toBe('{"a",0,#N/A;0,TRUE,0}');
  });
});
