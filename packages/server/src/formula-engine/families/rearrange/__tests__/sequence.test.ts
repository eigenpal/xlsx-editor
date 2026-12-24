/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// SEQUENCE: array positions, the size checks, and the forms that it refuses.
import { describe, expect, test } from 'bun:test';
import { array, arrayR } from './rearrange-eval';

const NOT = 'function-not-calculated SEQUENCE';

describe('SEQUENCE', () => {
  test('rows by columns, row by row, from start by step', () => {
    expect(array('SEQUENCE(3)')).toBe('{1;2;3}');
    expect(array('SEQUENCE(2,3)')).toBe('{1,2,3;4,5,6}');
    expect(array('SEQUENCE(2,2,10)')).toBe('{10,11;12,13}');
    expect(array('SEQUENCE(1,4,10,-5)')).toBe('{10,5,0,-5}');
    expect(array('SEQUENCE(2,2,0,0)')).toBe('{0,0;0,0}');
    expect(array('SEQUENCE(1)')).toBe('{1}');
    // Sizes take their integer part; arguments convert by design D3.
    expect(array('SEQUENCE(2.9,"2",TRUE)')).toBe('{1,2;3,4}');
    expect(array('SEQUENCE(1,3,-9007199254740991,1)')).toBe(
      '{-9007199254740991,-9007199254740990,-9007199254740989}'
    );
  });

  test('omitted columns, fractional steps, size checks and unsafe integers', () => {
    expect(array('SEQUENCE(0)')).toBe(NOT);
    expect(array('SEQUENCE(0.5)')).toBe(NOT);
    expect(array('SEQUENCE(2,-1)')).toBe(NOT);
    expect(array('SEQUENCE(3,1,0.5)')).toBe('{0.5;1.5;2.5}');
    expect(array('SEQUENCE(3,1,1,0.1)')).toBe('{1;1.1;1.2}');
    expect(array('SEQUENCE(2,1,9007199254740991)')).toBe(NOT);
    expect(array('SEQUENCE(3,1,1,4503599627370496)')).toBe(NOT);
    expect(array('SEQUENCE(3,,5)')).toBe('{5;6;7}');
    expect(array('SEQUENCE()')).toBe(NOT);
    expect(array('SEQUENCE(1,1,1,1,1)')).toBe(NOT);
    expect(array('SEQUENCE("x")')).toBe('#VALUE!');
    expect(array('SEQUENCE(2,1/0)')).toBe('#DIV/0!');
    expect(array('SEQUENCE({2,3})')).toBe('outside-subset array-operation');
  });

  test('the grid counts its items before it is made, and reads no cell', () => {
    // SEQUENCE and two numbers: 3 nodes. 6 items.
    expect(arrayR('SEQUENCE(2,3)')).toMatchObject({ steps: 3 + 6, reads: [] });
    expect(arrayR('SEQUENCE(1000,1000)').value).toBe('limit');
    expect(arrayR('SEQUENCE(1E300)').value).toBe(NOT);
    expect(arrayR('SEQUENCE(2,3)', {}, { maxRunSteps: 8 }).value).toBe('limit');
    expect(arrayR('SEQUENCE(2,3)', {}, { maxRunSteps: 9 }).value).toBe('{1,2,3;4,5,6}');
  });
});

test('MUNIT reserves a square before filling its diagonal', () => {
  expect(array('MUNIT(3)')).toBe('{1,0,0;0,1,0;0,0,1}');
  expect(array('MUNIT(2.5)')).toBe('{1,0;0,1}');
  expect(array('MUNIT(-1)')).toBe('#VALUE!');
  expect(array('MUNIT(0)')).toBe('#VALUE!');
  expect(array('MUNIT(#N/A)')).toBe('#N/A');
  expect(arrayR('MUNIT(10)', {}, { maxRunSteps: 101 }).value).toBe('limit');
  expect(arrayR('MUNIT(1E100)').value).toBe('limit');
  expect(arrayR('MUNIT(10)', {}, { maxRunSteps: 102 }).steps).toBe(102);
});
