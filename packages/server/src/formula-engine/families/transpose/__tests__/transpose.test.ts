/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// TRANSPOSE (ECMA-376 Part 1, 18.17.7.327) through the connected functions of an evaluation. The
// array reaches the formula through the functions that take several values: SUM (18.17.7.306),
// INDEX (18.17.7.166) and MATCH (18.17.7.204). Where one value is expected, the call is not
// calculated, and it reads no argument.
import { describe, expect, test } from 'bun:test';
import type { MemoryCell } from '../../../__tests__/memory-source';
import { RunCounter, resolveEngineLimits } from '../../../engine-limits';
import type { FunctionContext } from '../../../functions/table';
import { entries } from '../index';
import { TRANSPOSE, transposed } from '../transpose';
import { across, evalT, value } from './transpose-eval';

const NOT = 'function-not-calculated TRANSPOSE';
const X: MemoryCell = { f: 'X()' };

/** A1:C2 = 1, 2, 3 / 4, 5, 6. Its transpose is 1, 4 / 2, 5 / 3, 6. */
const GRID = { ...across(1, [1, 2, 3]), ...across(2, [4, 5, 6]) };

/** Each item of the transpose of `range`, row by row, as INDEX reads it. */
function itemsOf(range: string, rows: number, cols: number, cells: Record<string, MemoryCell>) {
  const out: string[][] = [];
  for (let r = 1; r <= rows; r += 1) {
    const line: string[] = [];
    for (let c = 1; c <= cols; c += 1)
      line.push(value(`INDEX(TRANSPOSE(${range}),${r},${c})`, cells));
    out.push(line);
  }
  return out;
}

describe('TRANSPOSE (18.17.7.327)', () => {
  test('the entries hold TRANSPOSE only', () => {
    expect([...entries().keys()]).toEqual(['TRANSPOSE']);
    expect(entries().get('TRANSPOSE')).toBe(TRANSPOSE);
    expect({ min: TRANSPOSE.min, max: TRANSPOSE.max, empty: TRANSPOSE.empty }).toEqual({
      min: 1,
      max: 1,
      empty: undefined,
    });
    expect(TRANSPOSE.kind(0)).toBe('many');
  });

  test('the example of the subclause: {10,20,30} gives {10;20;30}', () => {
    expect(value('SUM(TRANSPOSE({10,20,30}))')).toBe('60');
    expect(value('INDEX(TRANSPOSE({10,20,30}),2,1)')).toBe('20');
    expect(value('INDEX(TRANSPOSE({10,20,30}),3,1)')).toBe('30');
    // Three rows of one column: no second column, no fourth row.
    expect(value('INDEX(TRANSPOSE({10,20,30}),1,2)')).toBe('#REF!');
    expect(value('INDEX(TRANSPOSE({10,20,30}),4,1)')).toBe('#REF!');
  });

  test('a range of two rows gives two columns, row r of the source as column r', () => {
    expect(itemsOf('A1:C2', 3, 2, GRID)).toEqual([
      ['1', '4'],
      ['2', '5'],
      ['3', '6'],
    ]);
    expect(value('INDEX(TRANSPOSE(A1:C2),1,3)', GRID)).toBe('#REF!');
    expect(value('INDEX(TRANSPOSE(A1:C2),4,1)', GRID)).toBe('#REF!');
    expect(value('SUM(TRANSPOSE(A1:C2))', GRID)).toBe('21');
    // A whole column of the transpose is a row of the source.
    expect(value('SUM(INDEX(TRANSPOSE(A1:C2),0,2))', GRID)).toBe('15');
    expect(value('SUM(INDEX(TRANSPOSE(A1:C2),2,0))', GRID)).toBe('7');
  });

  test('a reference written in reverse is the same area', () => {
    expect(itemsOf('C2:A1', 3, 2, GRID)).toEqual(itemsOf('A1:C2', 3, 2, GRID));
    expect(itemsOf('A2:C1', 3, 2, GRID)).toEqual(itemsOf('A1:C2', 3, 2, GRID));
  });

  test('one row gives one column, and one column gives one row', () => {
    expect(itemsOf('A1:C1', 3, 1, GRID)).toEqual([['1'], ['2'], ['3']]);
    expect(itemsOf('A1:A2', 1, 2, GRID)).toEqual([['1', '4']]);
    expect(value('INDEX(TRANSPOSE(A1:A2),2,1)', GRID)).toBe('#REF!');
    expect(value('MATCH(5,TRANSPOSE(B1:B2),0)', GRID)).toBe('2');
    expect(value('MATCH(3,TRANSPOSE(A1:C1),0)', GRID)).toBe('3');
  });

  test('mixed values keep their types in their transposed places', () => {
    const cells = { ...across(1, [1, 'two', true]), ...across(2, [false, 'x', 2.5]) };
    expect(itemsOf('A1:C2', 3, 2, cells)).toEqual([
      ['1', 'FALSE'],
      ['"two"', '"x"'],
      ['TRUE', '2.5'],
    ]);
    // SUM reads numbers only from an array.
    expect(value('SUM(TRANSPOSE(A1:C2))', cells)).toBe('3.5');
    // MATCH needs one line: the 3x2 transpose is #VALUE! (`MatchTwoDimensions`).
    expect(value('MATCH("X",TRANSPOSE(A1:C2),0)', cells)).toBe('#VALUE!');
    expect(value('MATCH("X",TRANSPOSE(A2:C2),0)', cells)).toBe('2');
  });

  test('errors in cells are values of the array; SUM meets them in transposed order', () => {
    const cells = {
      ...across(1, [1, { error: '#DIV/0!' }]),
      ...across(2, [{ error: '#NUM!' }, 4]),
    };
    expect(itemsOf('A1:B2', 2, 2, cells)).toEqual([
      ['1', '#NUM!'],
      ['#DIV/0!', '4'],
    ]);
    // The source meets B1 first and the transpose meets A2 first (row by row).
    expect(value('SUM(A1:B2)', cells)).toBe('#DIV/0!');
    expect(value('SUM(TRANSPOSE(A1:B2))', cells)).toBe('#NUM!');
    for (const code of [
      '#NULL!',
      '#DIV/0!',
      '#VALUE!',
      '#REF!',
      '#NAME?',
      '#NUM!',
      '#N/A',
    ] as const)
      expect(value('INDEX(TRANSPOSE(A1:B1),2,1)', { A1: 0, B1: { error: code } })).toBe(code);
  });

  test('one value is a 1x1 array; an error or a stop as the argument stops the call', () => {
    expect(value('SUM(TRANSPOSE(5))')).toBe('5');
    expect(value('INDEX(TRANSPOSE("x"),1,1)')).toBe('"x"');
    expect(value('INDEX(TRANSPOSE(TRUE),1,1)')).toBe('TRUE');
    expect(value('INDEX(TRANSPOSE(5),1,2)')).toBe('#REF!');
    expect(value('SUM(TRANSPOSE(A1))', GRID)).toBe('1');
    expect(value('SUM(TRANSPOSE(1/0))')).toBe('#DIV/0!');
    expect(value('SUM(TRANSPOSE(#N/A))')).toBe('#N/A');
    expect(value('SUM(TRANSPOSE(Q1()))')).toBe('function-not-calculated Q1');
  });

  test('a range with an empty cell is not calculated: no value of the cell is stated', () => {
    // A 0 for the empty cell A2 would make AVERAGE 10 and not 15, MIN 0, and COUNT 3.
    const cells = { A1: 10, A3: 20 };
    for (const name of ['AVERAGE', 'MIN', 'COUNT', 'SUM'])
      expect([name, value(`${name}(TRANSPOSE(A1:A3))`, cells)]).toEqual([name, NOT]);
    expect(value('INDEX(TRANSPOSE(A1:A3),1,1)', cells)).toBe(NOT);
    // The empty cell can be the first, the last, or the only one.
    expect(value('SUM(TRANSPOSE(A2:A3))', cells)).toBe(NOT);
    expect(value('SUM(TRANSPOSE(A3:A4))', cells)).toBe(NOT);
    expect(value('SUM(TRANSPOSE(A2))', cells)).toBe(NOT);
    expect(value('SUM(TRANSPOSE(A1:C2))', {})).toBe(NOT);
    // An empty text is a value.
    expect(value('COUNT(TRANSPOSE(A1:A3))', { ...cells, A2: '' })).toBe('2');
  });

  test('where one value is expected, the call is not calculated and reads nothing', () => {
    expect(evalT('TRANSPOSE(A1:C2)', GRID)).toMatchObject({ value: NOT, reads: [] });
    expect(evalT('TRANSPOSE({1,2})', GRID)).toMatchObject({ value: NOT, reads: [] });
    expect(evalT('ABS(TRANSPOSE(A1:C2))', GRID)).toMatchObject({ value: NOT, reads: [] });
    expect(evalT('TRANSPOSE(A1:C2)+1', GRID)).toMatchObject({ value: NOT, reads: [] });
    expect(evalT('IF(TRUE,TRANSPOSE(A1:C2))', GRID)).toMatchObject({ value: NOT, reads: [] });
    // An argument that takes several values gives the call its place.
    expect(value('SUM(IF(TRUE,TRANSPOSE(A1:C2)))', GRID)).toBe('21');
  });

  test('argument counts and reference shapes', () => {
    expect(value('SUM(TRANSPOSE())')).toBe(NOT);
    expect(value('SUM(TRANSPOSE(A1,B1))', GRID)).toBe(NOT);
    expect(value('SUM(TRANSPOSE((A1:B1,A2:B2)))', GRID)).toBe(NOT);
    expect(value('SUM(TRANSPOSE(A1:B1 B1:C1))', GRID)).toBe('2');
    expect(value('SUM(TRANSPOSE(A1:B1 A2:B2))', GRID)).toBe('#NULL!');
  });

  test('an input that is not calculated stops the call', () => {
    expect(evalT('SUM(TRANSPOSE(A1:C2))', { ...GRID, B2: X })).toMatchObject({
      value: 'input-not-calculated B2',
      events: ['B2'],
    });
  });
});

describe('reads, storage and steps', () => {
  test('the call reads its reference once, sparse', () => {
    expect(evalT('SUM(TRANSPOSE(A1:C2))', GRID).reads).toEqual(['A1:C2']);
    expect(evalT('INDEX(TRANSPOSE(A1:C2),2,1)', GRID).reads).toEqual(['A1:C2']);
  });

  test('one step to read a cell, one to keep it, and one for each sixteen moves', () => {
    // SUM, TRANSPOSE and the range: 3 nodes. Then 1 area, 6 cells read and 6 kept, the moves of
    // 6 values, and 6 items that SUM reads.
    expect(evalT('SUM(TRANSPOSE(A1:C2))', GRID).steps).toBe(3 + 1 + 6 + 6 + 1 + 6);
    // An array constant: 3 nodes and its 3 items, then 3 read, 3 kept, the moves, and 3 for SUM.
    expect(evalT('SUM(TRANSPOSE({1,2,3}))').steps).toBe(3 + 3 + 3 + 3 + 1 + 3);
    // One value: kept, moved, and read by SUM.
    expect(evalT('SUM(TRANSPOSE(5))').steps).toBe(3 + 1 + 1 + 1);
  });

  test('the step cap bounds the new array', () => {
    const steps = evalT('SUM(TRANSPOSE(A1:C2))', GRID).steps;
    expect(evalT('SUM(TRANSPOSE(A1:C2))', GRID, { maxRunSteps: steps }).value).toBe('21');
    expect(evalT('SUM(TRANSPOSE(A1:C2))', GRID, { maxRunSteps: steps - 1 }).value).toBe('limit');
  });

  test('a large area costs its cells before the first empty one, never its size', () => {
    // A whole column holds 1,048,576 positions, over the step cap of a run.
    const column = { A1: 1, A2: 2, A3: 3 };
    const whole = evalT('SUM(TRANSPOSE(A:A))', column);
    expect(whole).toMatchObject({ value: NOT, reads: ['A1:A1048576'] });
    expect(whole.steps).toBeLessThan(15);
    // Row 1 has no cell after C1, so the walk stops at A2 and never reads B2 and C2.
    const rows = evalT('SUM(TRANSPOSE(1:2))', GRID);
    expect(rows.value).toBe(NOT);
    expect(rows.steps).toBe(3 + 1 + 4 + 3);
  });

  test('a direct call makes a new array and leaves the source unchanged', () => {
    const counter = new RunCounter(resolveEngineLimits({ maxRunSteps: 100 }));
    const context: FunctionContext = {
      kind: 'many',
      counter,
      values(value, visit) {
        if (value.kind !== 'array') throw new Error('only the array is read');
        value.items.forEach((item, i) => visit(item, Math.floor(i / value.cols), i % value.cols));
        return undefined;
      },
    };
    const items = [1, 2, 3, 4, 5, 6].map((v) => ({ kind: 'number' as const, value: v }));
    const source = { kind: 'array' as const, rows: 2, cols: 3, items };
    const out = transposed(source, context);
    expect(out).toEqual({
      kind: 'array',
      rows: 3,
      cols: 2,
      items: [1, 4, 2, 5, 3, 6].map((v) => ({ kind: 'number', value: v })),
    });
    expect(source.items.map((i) => i.value)).toEqual([1, 2, 3, 4, 5, 6]);
    expect(counter.steps).toBe(6 + 1);
    // A start where one value is expected takes no argument.
    const call = TRANSPOSE.start(1, { ...context, kind: 'one' });
    expect(call.next()).toBeUndefined();
    expect(call.value()).toEqual({
      kind: 'unsupported',
      reason: 'function-not-calculated',
      subject: 'TRANSPOSE',
    });
  });
});
