/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// HSTACK, VSTACK and EXPAND: exact arrays, reads and steps, and the forms that they refuse.
import { describe, expect, test } from 'bun:test';
import type { MemoryCell } from '../../../__tests__/memory-source';
import { across, array, arrayR } from './rearrange-eval';

/** A1:B2 = 1, 2 / 3, 4; D1:D2 = 5 / 6; A4:B4 = "x", TRUE. */
const GRID = {
  ...across(1, [1, 2, undefined, 5]),
  ...across(2, [3, 4, undefined, 6]),
  ...across(4, ['x', true]),
};

describe('HSTACK and VSTACK', () => {
  test('grids side by side and one under the other, in order', () => {
    expect(array('HSTACK(A1:B2,D1:D2)', GRID)).toBe('{1,2,5;3,4,6}');
    expect(array('HSTACK(D1:D2,A1:B2,D1:D2)', GRID)).toBe('{5,1,2,5;6,3,4,6}');
    expect(array('VSTACK(A1:B2,A4:B4)', GRID)).toBe('{1,2;3,4;"x",TRUE}');
    expect(array('VSTACK({1,2},{3,4},{5,6})')).toBe('{1,2;3,4;5,6}');
    expect(array('HSTACK(1,"a",FALSE)')).toBe('{1,"a",FALSE}');
    expect(array('VSTACK(1,2)')).toBe('{1;2}');
    expect(array('HSTACK(A1:B2)', GRID)).toBe('{1,2;3,4}');
  });

  test('cells with no value are 0, and errors in a grid keep their places', () => {
    expect(array('HSTACK(A1:A2,C1:C2)', GRID)).toBe('{1,0;3,0}');
    const cells = { ...GRID, B1: { error: '#NUM!' } as MemoryCell };
    expect(array('VSTACK(A1:B2,A4:B4)', cells)).toBe('{1,#NUM!;3,4;"x",TRUE}');
  });

  test('grids of different heights or widths add #N/A beyond their edges', () => {
    expect(array('HSTACK(A1:B2,A4:B4)', GRID)).toBe('{1,2,"x",TRUE;3,4,#N/A,#N/A}');
    expect(array('VSTACK(A1:B2,D1:D2)', GRID)).toBe('{1,2;3,4;5,#N/A;6,#N/A}');
    expect(array('VSTACK({1,2},3)')).toBe('{1,2;3,#N/A}');
    expect(array('HSTACK({1,2},3)')).toBe('{1,2,3}');
    expect(array('HSTACK(A1:B2,(A1,B1))', GRID)).toBe('function-not-calculated HSTACK');
    expect(array('HSTACK(1,#N/A)')).toBe('#N/A');
    expect(array('HSTACK()')).toBe('function-not-calculated HSTACK');
  });

  test('each grid reads once, and the result counts its items first', () => {
    expect(arrayR('HSTACK(A1:B2,D1:D2)', GRID)).toMatchObject({ reads: ['A1:B2', 'D1:D2'] });
    // HSTACK and two ranges: 3 nodes. 6 items, then 2 areas and 6 cells read.
    expect(arrayR('HSTACK(A1:B2,D1:D2)', GRID).steps).toBe(3 + 6 + 2 + 6);
    expect(arrayR('VSTACK(A:A,B:B)', GRID)).toMatchObject({ value: 'limit', reads: [] });
  });
});

describe('EXPAND', () => {
  test('a larger grid with the pad in each added position', () => {
    expect(array('EXPAND(A1:B2,3,3,0)', GRID)).toBe('{1,2,0;3,4,0;0,0,0}');
    expect(array('EXPAND(A1:B2,3,2,"-")', GRID)).toBe('{1,2;3,4;"-","-"}');
    expect(array('EXPAND(A1:B2,2,4,TRUE)', GRID)).toBe('{1,2,TRUE,TRUE;3,4,TRUE,TRUE}');
    expect(array('EXPAND(7,2,2,"p")')).toBe('{7,"p";"p","p"}');
    // Columns keep the width of the grid when absent.
    expect(array('EXPAND({1,2},2.9)')).toBe('{1,2;#N/A,#N/A}');
    expect(array('EXPAND({1,2},2,2,9)')).toBe('{1,2;9,9}');
    // No added position: the pad is not used, so none is needed.
    expect(array('EXPAND(A1:B2,2)', GRID)).toBe('{1,2;3,4}');
    expect(array('EXPAND(A1:B2,2,2,#N/A)', GRID)).toBe('{1,2;3,4}');
    // A cell of the grid with no value stays 0, not the pad.
    expect(array('EXPAND(B1:C2,2,3,"p")', GRID)).toBe('{2,0,"p";4,0,"p"}');
  });

  test('padding defaults to #N/A and a smaller size is refused', () => {
    const NOT = 'function-not-calculated EXPAND';
    expect(array('EXPAND(A1:B2,1,2,0)', GRID)).toBe(NOT);
    expect(array('EXPAND(A1:B2,2,1,0)', GRID)).toBe(NOT);
    expect(array('EXPAND(A1:B2,3)', GRID)).toBe('{1,2;3,4;#N/A,#N/A}');
    expect(array('EXPAND(A1:B2,3,2,#N/A)', GRID)).toBe('{1,2;3,4;#N/A,#N/A}');
    expect(array('EXPAND(A1:B2,3,2,Z9)', GRID)).toBe(NOT);
    expect(array('EXPAND(A1:B2,3,,0)', GRID)).toBe('{1,2;3,4;0,0}');
    expect(array('EXPAND(A1:B2,"x",2,0)', GRID)).toBe('#VALUE!');
  });

  test('the result counts its items before it is made', () => {
    // EXPAND, the range, and three values: 5 nodes. 9 items, then 1 area and 4 cells read.
    expect(arrayR('EXPAND(A1:B2,3,3,0)', GRID).steps).toBe(5 + 9 + 1 + 4);
    expect(arrayR('EXPAND(A1,1000,1000,0)', GRID)).toMatchObject({ value: 'limit', reads: [] });
    expect(arrayR('EXPAND(A1,1E300,1E300,0)', GRID)).toMatchObject({ value: 'limit', reads: [] });
  });
});
