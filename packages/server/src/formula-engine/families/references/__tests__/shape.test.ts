/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ROW (ECMA-376 Part 1, 18.17.7.281), COLUMN (18.17.7.42), ROWS (18.17.7.282), COLUMNS
// (18.17.7.43) and AREAS (18.17.7.10) through the connected functions of an evaluation.
import { describe, expect, test } from 'bun:test';
import { evalRef, GRID, PROBES, value } from './reference-eval';

describe('the examples of each subclause', () => {
  test('ROW (18.17.7.281)', () => {
    expect(evalRef('ROW()', {}, { at: { row: 15, col: 0 } }).value).toBe('16');
    expect(value('ROW(E17:G17)')).toBe('17');
    // A vertical array of 16 and 17, where one value is expected: its first element.
    expect(value('ROW(E16:G17)')).toBe('16');
  });

  test('COLUMN (18.17.7.42)', () => {
    expect(evalRef('COLUMN()', {}, { at: { row: 0, col: 3 } }).value).toBe('4');
    expect(value('COLUMN(E17:E19)')).toBe('5');
    expect(value('COLUMN(E16:F17)')).toBe('5');
  });

  test('ROWS (18.17.7.282) and COLUMNS (18.17.7.43)', () => {
    expect(value('ROWS(E16:H16)')).toBe('1');
    expect(value('ROWS(E16:G18)')).toBe('3');
    expect(value('ROWS({1,2;3,4})')).toBe('2');
    expect(value('COLUMNS(E16:F16)')).toBe('2');
    expect(value('COLUMNS(E16:G18)')).toBe('3');
    expect(value('COLUMNS({1,2;3,4})')).toBe('2');
  });

  test('AREAS (18.17.7.10)', () => {
    expect(value('AREAS(E312)')).toBe('1');
    expect(value('AREAS(E311:F313)')).toBe('1');
    expect(value('AREAS((E312:F314,G316:H316,G311))')).toBe('3');
    expect(value('AREAS((E312:F314 E313:F314 F312:F314))')).toBe('1');
  });
});

describe('ROW and COLUMN', () => {
  test('the formula cell, one cell, and the first row or column of a range', () => {
    expect(value('ROW()')).toBe('2');
    expect(value('COLUMN()')).toBe('8');
    expect(value('ROW(C5:D6)')).toBe('5');
    expect(value('COLUMN(C5:D6)')).toBe('3');
    expect(value('ROW(A1:A5)')).toBe('1');
    expect(value('COLUMN(A8:E8)')).toBe('1');
    expect(value('ROW(Z1)')).toBe('1');
    expect(value('COLUMN(Z1)')).toBe('26');
    expect(value('ROW(XFD1048576)')).toBe('1048576');
    expect(value('COLUMN(XFD1048576)')).toBe('16384');
    expect(value('ROW(3:5)')).toBe('3');
    expect(value('COLUMN(C:E)')).toBe('3');
  });

  test('several areas with a gap are #REF!; touching or overlapping areas are not calculated', () => {
    expect(value('ROW((A1,A3))')).toBe('#REF!');
    expect(value('COLUMN((A1,C1))')).toBe('#REF!');
    expect(value('ROW((A1,A2))')).toBe('function-not-calculated ROW');
    expect(value('COLUMN((A1:B2,B2))')).toBe('function-not-calculated COLUMN');
  });

  test('an array result where several values are expected is not calculated', () => {
    expect(value('SUM(ROW(A1:A3))')).toBe('function-not-calculated ROW');
    expect(value('SUM(COLUMN(A1:C1))')).toBe('function-not-calculated COLUMN');
    // One row or one column is one value in either place.
    expect(value('SUM(ROW(A2:C2))')).toBe('2');
    expect(value('SUM(COLUMN(C1:C9),ROW())')).toBe('5');
  });

  test('a value that is not a reference is not calculated; an error stops', () => {
    expect(value('ROW(1)')).toBe('function-not-calculated ROW');
    expect(value('COLUMN({1,2})')).toBe('function-not-calculated COLUMN');
    expect(value('ROW(1/0)')).toBe('#DIV/0!');
    expect(value('COLUMN(Missing!A1)')).toBe('#REF!');
  });
});

describe('ROWS and COLUMNS', () => {
  test('a reference, an array, and one value', () => {
    expect(value('ROWS(A1:A5)')).toBe('5');
    expect(value('COLUMNS(A8:E8)')).toBe('5');
    expect(value('ROWS({1;2;3})')).toBe('3');
    expect(value('COLUMNS({1;2;3})')).toBe('1');
    expect(value('ROWS(Z1)')).toBe('1');
    expect(value('COLUMNS(A1)')).toBe('1');
    // One value is a 1x1 array (18.17.2.4).
    expect(value('ROWS(1)')).toBe('1');
    expect(value('COLUMNS("x")')).toBe('1');
  });

  test('whole columns and rows count the grid with no read and no allocation', () => {
    const rows = evalRef('ROWS(A:A)');
    expect(rows.value).toBe('1048576');
    expect(rows.steps).toBeLessThan(10);
    expect(value('COLUMNS(1:1)')).toBe('16384');
  });

  test('several areas with a gap are #NULL!; touching or overlapping areas are not calculated', () => {
    expect(value('ROWS((A1,A3))')).toBe('#NULL!');
    expect(value('COLUMNS((A1,C1))')).toBe('#NULL!');
    expect(value('ROWS((A1:A2,A3))')).toBe('function-not-calculated ROWS');
    expect(value('COLUMNS((A1:B1,B1))')).toBe('function-not-calculated COLUMNS');
  });

  test('an error stops', () => {
    expect(value('ROWS(Z5)', PROBES)).toBe('1');
    expect(value('ROWS(1/0)')).toBe('#DIV/0!');
    expect(value('COLUMNS(Missing!A1:B2)')).toBe('#REF!');
  });
});

describe('AREAS', () => {
  test('unions and intersections', () => {
    expect(value('AREAS(A1:B2)')).toBe('1');
    expect(value('AREAS((A1,B1:C2))')).toBe('2');
    expect(value('AREAS(A1:B2 B2:C3)')).toBe('1');
    expect(value('AREAS(A1:B2 D4)')).toBe('#NULL!');
    expect(value('AREAS(Z1)')).toBe('1');
    expect(value('AREAS((A1,A1,A1))')).toBe('3');
  });

  test('a value that is not a reference is not calculated', () => {
    expect(value('AREAS(1)')).toBe('function-not-calculated AREAS');
    expect(value('AREAS({1,2})')).toBe('function-not-calculated AREAS');
    expect(value('AREAS(1/0)')).toBe('#DIV/0!');
  });

  test('a defined name gives its reference', () => {
    const names = [{ name: 'Rate', text: 'S!$A$1:$B$4' }];
    expect(evalRef('AREAS(Rate)', {}, { names }).value).toBe('1');
    expect(evalRef('ROWS(Rate)', {}, { names }).value).toBe('4');
    expect(evalRef('COLUMN(Rate)', {}, { names }).value).toBe('1');
  });
});

describe('inspection reads no cell', () => {
  test('an unknown cell, a formula cell and an error cell in the area are not inputs', () => {
    const cells = { A1: 'unknown' as const, A2: { f: 'X()' }, A3: { error: '#N/A' as const } };
    for (const [text, expected] of [
      ['ROWS(A1:A3)', '3'],
      ['COLUMNS(A1:A3)', '1'],
      ['ROW(A2:A3)', '2'],
      ['COLUMN(A3)', '1'],
      ['AREAS((A1,A3))', '2'],
    ]) {
      const r = evalRef(text!, cells);
      expect(r.value).toBe(expected!);
      expect(r.reads).toEqual([]);
      expect(r.events).toEqual([]);
      expect(r.calls.cell + r.calls.cells).toBe(0);
    }
  });

  test('the results of the first set compose: INDEX gives a reference', () => {
    expect(value('ROW(INDEX(A1:C5,3,2))', GRID)).toBe('3');
    expect(value('COLUMN(INDEX(A1:C5,3,2))', GRID)).toBe('2');
    expect(value('ROWS(INDEX(A1:C5,0,2))', GRID)).toBe('5');
    expect(value('COLUMNS(INDEX(A1:C5,2,0))', GRID)).toBe('3');
    expect(value('AREAS(INDEX((A1:B2,C3),1,1,2))', GRID)).toBe('1');
  });

  test('a run at its step cap gives a limit', () => {
    expect(evalRef('ROWS((A1,A3,A5,A7))', {}, { limits: { maxRunSteps: 5 } }).value).toBe('limit');
  });
});
