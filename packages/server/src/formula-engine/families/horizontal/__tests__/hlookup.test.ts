/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// HLOOKUP (ECMA-376 Part 1, 18.17.7.143) through the connected functions of an evaluation: the
// examples of the subclause, the exact and approximate searches, patterns, conversions, errors,
// shapes and limits, the reads and steps of each call, and the same results as VLOOKUP
// (18.17.7.343) over the transposed table.
import { describe, expect, test } from 'bun:test';
import { formatCellRef } from '@xlsx-editor.dev/core/store';
import { RunCounter, resolveEngineLimits } from '../../../engine-limits';
import type { MemoryCell } from '../../../__tests__/memory-source';
import { HLOOKUP } from '../hlookup';
import { entries } from '../index';
import { across, evalH, value } from './horizontal-eval';

const NOT = 'function-not-calculated HLOOKUP';
const X: MemoryCell = { f: 'X()' };

/** The table of the subclause: A1:C4. */
const PARTS = {
  ...across(1, ['Axles', 'Bearings', 'Bolts']),
  ...across(2, [4, 6, 9]),
  ...across(3, [5, 7, 10]),
  ...across(4, [6, 8, 11]),
};

/** A1:E1 = 1, 3, 5, 7, 9; A2:E2 = a to e; A3:E3 = 10 to 50. */
const GRID = {
  ...across(1, [1, 3, 5, 7, 9]),
  ...across(2, ['a', 'b', 'c', 'd', 'e']),
  ...across(3, [10, 20, 30, 40, 50]),
};

describe('HLOOKUP (18.17.7.143)', () => {
  test('the entries hold HLOOKUP only', () => {
    expect([...entries().keys()]).toEqual(['HLOOKUP']);
    expect(entries().get('HLOOKUP')).toBe(HLOOKUP);
    expect({ min: HLOOKUP.min, max: HLOOKUP.max, empty: HLOOKUP.empty }).toEqual({
      min: 3,
      max: 4,
      empty: undefined,
    });
    expect([0, 1, 2, 3].map((i) => HLOOKUP.kind(i))).toEqual(['one', 'many', 'one', 'one']);
  });

  test('the examples of the subclause', () => {
    expect(value('HLOOKUP("Axles",A1:C4,2,TRUE)', PARTS)).toBe('4');
    expect(value('HLOOKUP("Bearings",A1:C4,3,FALSE)', PARTS)).toBe('7');
    expect(value('HLOOKUP("B",A1:C4,3,TRUE)', PARTS)).toBe('5');
    expect(value('HLOOKUP("Bolts",A1:C4,4)', PARTS)).toBe('11');
  });

  test('an exact match takes the leftmost equal key, and #N/A for none', () => {
    const cells = { ...GRID, ...across(1, [1, 3, 3, 7, 9]) };
    expect(value('HLOOKUP(3,A1:E3,2,FALSE)', cells)).toBe('"b"');
    expect(value('HLOOKUP(4,A1:E3,2,FALSE)', cells)).toBe('#N/A');
    expect(value('HLOOKUP(9,A1:E3,3,0)', GRID)).toBe('50');
    // Unsorted keys need no order for an exact match.
    expect(value('HLOOKUP(5,{9,5,1;"x","y","z"},2,FALSE)')).toBe('"y"');
    // Logical keys compare as themselves, never as numbers.
    expect(value('HLOOKUP(TRUE,{1,TRUE;"n","t"},2,FALSE)')).toBe('"t"');
    expect(value('HLOOKUP(1,{TRUE,1;"t","n"},2,FALSE)')).toBe('"n"');
    // Text and numbers do not match each other.
    expect(value('HLOOKUP("3",A1:E3,2,FALSE)', GRID)).toBe('#N/A');
    expect(value('HLOOKUP(1,{"1";"x"},2,FALSE)')).toBe('#N/A');
    // An empty key is skipped; an error key never matches.
    expect(value('HLOOKUP(7,A1:E3,2,FALSE)', { ...GRID, B1: { error: '#DIV/0!' } })).toBe('"d"');
    const gaps = { ...across(1, [1, undefined, 5]), ...across(2, ['a', 'b', 'c']) };
    expect(value('HLOOKUP(5,A1:C2,2,FALSE)', gaps)).toBe('"c"');
  });

  test('texts match without case, and a pattern matches by ? * and ~', () => {
    expect(value('HLOOKUP("bOLTS",A1:C4,2,FALSE)', PARTS)).toBe('9');
    expect(value('HLOOKUP("B*",A1:C4,2,FALSE)', PARTS)).toBe('6');
    expect(value('HLOOKUP("*s",A1:C4,2,FALSE)', PARTS)).toBe('4');
    expect(value('HLOOKUP("?olts",A1:C4,2,FALSE)', PARTS)).toBe('9');
    expect(value('HLOOKUP("b?",A1:C4,2,FALSE)', PARTS)).toBe('#N/A');
    expect(value('HLOOKUP("*",A1:C4,4,FALSE)', PARTS)).toBe('6');
    const marks = across(1, ['a*b', 'a?b', 'axb', 'a~b']);
    const rows = { ...marks, ...across(2, [1, 2, 3, 4]) };
    expect(value('HLOOKUP("a~*b",A1:D2,2,FALSE)', rows)).toBe('1');
    expect(value('HLOOKUP("a~?b",A1:D2,2,FALSE)', rows)).toBe('2');
    expect(value('HLOOKUP("a?b",A1:D2,2,FALSE)', rows)).toBe('1');
    expect(value('HLOOKUP("a~~b",A1:D2,2,FALSE)', rows)).toBe('4');
    // An approximate match reads no pattern: `*` is outside the ordered texts.
    expect(value('HLOOKUP("B*",A1:C4,2,TRUE)', PARTS)).toBe('text-locale');
  });

  test('an approximate match takes the last key at or below the value', () => {
    expect(value('HLOOKUP(6,A1:E3,2)', GRID)).toBe('"c"');
    expect(value('HLOOKUP(5,A1:E3,2,TRUE)', GRID)).toBe('"c"');
    expect(value('HLOOKUP(100,A1:E3,3,1)', GRID)).toBe('50');
    expect(value('HLOOKUP(0.5,A1:E3,2)', GRID)).toBe('#N/A');
    expect(value('HLOOKUP("bz",A2:E3,2)', GRID)).toBe('20');
    expect(value('HLOOKUP("A",A2:E3,2)', GRID)).toBe('10');
    expect(value('HLOOKUP(2.5,{1,2,3;"a","b","c"},2)')).toBe('"b"');
  });

  test('an approximate match refuses keys out of order, mixed, or with gaps', () => {
    expect(value('HLOOKUP(5,{3,1,7;1,2,3},2)')).toBe('unsorted-lookup');
    expect(value('HLOOKUP(5,{1,3,3;1,2,3},2)')).toBe('unsorted-lookup');
    // The order of 18.17.7.143 across types (numbers, A-Z, FALSE, TRUE) is not guessed.
    expect(value('HLOOKUP(5,{1,"a",TRUE;1,2,3},2)')).toBe('unsorted-lookup');
    expect(value('HLOOKUP("a",{1,2,"x";1,2,3},2)')).toBe('unsorted-lookup');
    expect(value('HLOOKUP(TRUE,{FALSE,TRUE;1,2},2)')).toBe('unsorted-lookup');
    const gap = { ...across(1, [1, undefined, 5]), ...across(2, ['a', 'b', 'c']) };
    expect(value('HLOOKUP(5,A1:C2,2,TRUE)', gap)).toBe('unsorted-lookup');
    expect(value('HLOOKUP(5,A1:E3,2)', { ...GRID, C1: { error: '#N/A' } })).toBe('unsorted-lookup');
  });

  test('a key and a lookup value that are equal at 15 digits only are not calculated', () => {
    // 0.1+0.2 is 0.30000000000000004. `Doubles!A2` of the committed cases reads it as 0.3.
    const cells = { ...across(1, [0.1, 0.1 + 0.2, 0.5]), ...across(2, ['a', 'b', 'c']) };
    expect(value('HLOOKUP(0.3,A1:C2,2,FALSE)', cells)).toBe(NOT);
    expect(value('HLOOKUP(0.3,A1:C2,2,TRUE)', cells)).toBe(NOT);
    expect(value('HLOOKUP(0.1+0.2,{0.1,0.3,0.5;1,2,3},2,FALSE)')).toBe(NOT);
    // The lookup value is above the key in one reading and equal in the other: one result.
    expect(value('HLOOKUP(0.1+0.2,{0.1,0.3,0.5;1,2,3},2,TRUE)')).toBe('2');
    // The other keys decide.
    expect(value('HLOOKUP(0.1,A1:C2,2,FALSE)', cells)).toBe('"a"');
    expect(value('HLOOKUP(0.5,A1:C2,2,FALSE)', cells)).toBe('"c"');
    expect(value('HLOOKUP(0.4,A1:C2,2,TRUE)', cells)).toBe('"b"');
    expect(value('HLOOKUP(0.1+0.2,A1:C2,2,FALSE)', cells)).toBe('"b"');
    // The leftmost equal key is the first or the second one.
    const both = { ...across(1, [0.1 + 0.2, 0.3]), ...across(2, ['a', 'b']) };
    expect(value('HLOOKUP(0.3,A1:B2,2,FALSE)', both)).toBe(NOT);
    // After a definite match, a later key changes nothing.
    expect(value('HLOOKUP(0.1+0.2,A1:B2,2,FALSE)', both)).toBe('"a"');
    // Two keys side by side are ascending in one reading only.
    const pair = { ...across(1, [0.3, 0.1 + 0.2, 0.5]), ...across(2, ['a', 'b', 'c']) };
    expect(value('HLOOKUP(0.5,A1:C2,2,TRUE)', pair)).toBe(NOT);
  });

  test('an empty lookup value is the text ""', () => {
    expect(value('HLOOKUP(Z9,A1:E3,2)', GRID)).toBe('#N/A');
    expect(value('HLOOKUP(Z9,A1:E3,2,FALSE)', GRID)).toBe('#N/A');
    expect(value('HLOOKUP(Z9,{"","a";1,2},2,TRUE)')).toBe('1');
    expect(value('HLOOKUP(Z9,{"a","";1,2},2,FALSE)')).toBe('2');
  });

  test('text outside ASCII is refused', () => {
    expect(value('HLOOKUP("é",A1:C4,2,FALSE)', PARTS)).toBe('text-locale');
    expect(value('HLOOKUP("x",{"é","x";1,2},2,FALSE)')).toBe('text-locale');
    // The exact search stops at its first match, before a later text.
    expect(value('HLOOKUP("x",{"x","é";1,2},2,FALSE)')).toBe('1');
    expect(value('HLOOKUP("a-b",{"a";1},2,TRUE)')).toBe('text-locale');
  });

  test('row-index-num: below 1 is #VALUE!, above the rows is #REF!, a fraction is truncated', () => {
    expect(value('HLOOKUP(5,A1:E3,0)', GRID)).toBe('#VALUE!');
    expect(value('HLOOKUP(5,A1:E3,0.9)', GRID)).toBe('#VALUE!');
    expect(value('HLOOKUP(5,A1:E3,-1)', GRID)).toBe('#VALUE!');
    // (0.7+0.1)*10-5 is 2.999999999999999: 3 at 15 significant digits. The second is 1 there.
    for (const row of ['(0.7+0.1)*10-5', '0.9999999999999999'])
      expect(value(`HLOOKUP(5,A1:E3,${row})`, GRID)).toBe('function-not-calculated HLOOKUP');
    expect(value('HLOOKUP(5,A1:E3,4)', GRID)).toBe('#REF!');
    expect(value('HLOOKUP(5,A1:E3,3.99)', GRID)).toBe('30');
    expect(value('HLOOKUP(5,A1:E3,1)', GRID)).toBe('5');
    // A number by design D3: a numeric text, a logical value, and an empty cell (0).
    expect(value('HLOOKUP(5,A1:E3,"2")', GRID)).toBe('"c"');
    expect(value('HLOOKUP(5,A1:E3,TRUE)', GRID)).toBe('5');
    expect(value('HLOOKUP(5,A1:E3,Z9)', GRID)).toBe('#VALUE!');
    expect(value('HLOOKUP(5,A1:E3,"two")', GRID)).toBe('#VALUE!');
    // The row checks come before the search: an absent key with a bad row is the row error.
    expect(value('HLOOKUP(99,A1:E3,4,FALSE)', GRID)).toBe('#REF!');
  });

  test('range-lookup-flag: TRUE when omitted, a logical value, and no empty flag', () => {
    expect(value('HLOOKUP(6,A1:E3,2,1)', GRID)).toBe('"c"');
    expect(value('HLOOKUP(6,A1:E3,2,0)', GRID)).toBe('#N/A');
    expect(value('HLOOKUP(6,A1:E3,2,Z9)', GRID)).toBe('#N/A');
    expect(value('HLOOKUP(6,A1:E3,2,"x")', GRID)).toBe('text-conversion');
    expect(value('HLOOKUP(6,A1:E3,2,"TRUE")', GRID)).toBe('text-conversion');
    // No subclause or record states the value of an empty flag for HLOOKUP.
    expect(value('HLOOKUP(6,A1:E3,2,)', GRID)).toBe(NOT);
    expect(value('HLOOKUP(,A1:E3,2)', GRID)).toBe(NOT);
  });

  test('argument counts and table shapes', () => {
    expect(value('HLOOKUP(1,A1:E3)', GRID)).toBe(NOT);
    expect(value('HLOOKUP(1,A1:E3,2,TRUE,1)', GRID)).toBe(NOT);
    expect(value('HLOOKUP(1,(A1:B3,C1:E3),2)', GRID)).toBe(NOT);
    // One value is a 1x1 array; a 1x1 reference is one key.
    expect(value('HLOOKUP(2,1,1)')).toBe('1');
    expect(value('HLOOKUP(0,1,1)')).toBe('#N/A');
    expect(value('HLOOKUP(1,1,2)')).toBe('#REF!');
    expect(value('HLOOKUP(5,C1,1,FALSE)', GRID)).toBe('5');
    // A table of one row; a table of one column.
    expect(value('HLOOKUP(7,A1:E1,1)', GRID)).toBe('7');
    expect(value('HLOOKUP(1,A1:A3,3,FALSE)', GRID)).toBe('10');
    expect(value('HLOOKUP(2,A1:A3,3)', GRID)).toBe('10');
    // Whole rows: only the existing cells of the top row are keys.
    expect(value('HLOOKUP(9,1:3,3,FALSE)', GRID)).toBe('50');
    expect(value('HLOOKUP(1000,1:3,2)', GRID)).toBe('"e"');
    // Whole columns: the top row is row 1.
    expect(value('HLOOKUP(3,A:E,2,FALSE)', GRID)).toBe('"b"');
  });

  test('the result is the value of the one cell found; an empty cell is 0', () => {
    const { B2: _gone, ...noB2 } = GRID;
    expect(value('HLOOKUP(3,A1:E3,2,FALSE)', noB2)).toBe('0');
    const sparse = { ...across(1, [1, 2]), A2: 'x' };
    expect(value('HLOOKUP(2,A1:B2,2,FALSE)', sparse)).toBe('0');
    expect(value('HLOOKUP(2,A1:B2,2,FALSE)=""', sparse)).toBe('FALSE');
    expect(value('HLOOKUP(2,{1,2;"x",FALSE},2,FALSE)')).toBe('FALSE');
    expect(value('HLOOKUP(2,A1:B2,2,FALSE)', { ...sparse, B2: { error: '#NUM!' } })).toBe('#NUM!');
    expect(value('SUM(HLOOKUP(1,A1:B2,2,FALSE),1)', { ...sparse, A2: true })).toBe('2');
    // The value, never a reference: a range around it sums one value.
    expect(value('SUM(HLOOKUP(1,A1:E3,3,FALSE))', GRID)).toBe('10');
  });

  test('stops: an unsupported argument first, then the leftmost error', () => {
    const cells = { ...GRID, Z1: X, Z2: { f: 'Y()' } };
    expect(evalH('HLOOKUP(Z1,A1:E3,Z2)', cells)).toMatchObject({
      value: 'input-not-calculated Z1',
      events: ['Z1', 'Z2'],
    });
    expect(evalH('HLOOKUP(1/0,A1:E3,Z2)', cells)).toMatchObject({
      value: 'input-not-calculated Z2',
      events: ['Z2'],
    });
    expect(value('HLOOKUP(#N/A,A1:E3,1/0)', GRID)).toBe('#N/A');
    expect(value('HLOOKUP(1,A1:E3,#REF!,1/0)', GRID)).toBe('#REF!');
    expect(value('HLOOKUP(1,A1:E3,2,#NUM!)', GRID)).toBe('#NUM!');
    // The lookup value takes one value: a range meets the formula column H at H20, no cell.
    expect(value('HLOOKUP(A1:E1,A1:E3,2,FALSE)', GRID)).toBe('#VALUE!');
  });

  test('a formula in the found cell is the only result input that the call reaches', () => {
    const cells = { ...GRID, B2: X, D2: X };
    expect(evalH('HLOOKUP(3,A1:E3,2,FALSE)', cells)).toMatchObject({
      value: 'input-not-calculated B2',
      events: ['B2'],
    });
    expect(evalH('HLOOKUP(1,A1:E3,2,FALSE)', cells)).toMatchObject({ value: '"a"', events: [] });
    // A key that is a formula is an input of the search.
    expect(evalH('HLOOKUP(5,A1:E3,2,FALSE)', { ...GRID, A1: X })).toMatchObject({
      value: 'input-not-calculated A1',
      events: ['A1'],
    });
  });
});

describe('reads and steps (design D6)', () => {
  test('the call reads the top row and one result cell', () => {
    // An exact search stops at its first match, so the read ends there.
    expect(evalH('HLOOKUP(5,A1:E3,3,FALSE)', GRID)).toMatchObject({
      value: '30',
      reads: ['A1:C1', 'C3'],
    });
    // An approximate search reads every key to check the order.
    expect(evalH('HLOOKUP(6,A1:E3,2)', GRID)).toMatchObject({
      value: '"c"',
      reads: ['A1:E1', 'C2'],
    });
    // No match: no result cell.
    expect(evalH('HLOOKUP(4,A1:E3,2,FALSE)', GRID)).toMatchObject({ reads: ['A1:E1'] });
    // A row error reads no key.
    expect(evalH('HLOOKUP(4,A1:E3,9,FALSE)', GRID)).toMatchObject({ reads: [] });
    // A whole row: the exact search ends at its match, and the approximate one at the last cell.
    expect(evalH('HLOOKUP(9,1:3,3,FALSE)', GRID).reads).toEqual(['A1:E1', 'E3']);
    expect(evalH('HLOOKUP(1000,1:3,3)', GRID).reads).toEqual(['A1:XFD1', 'E3']);
    // The cost follows the existing cells, never the size of the table.
    for (const [whole, small] of [
      ['HLOOKUP(1000,1:3,3)', 'HLOOKUP(1000,A1:E3,3)'],
      ['HLOOKUP(9,1:1048576,3,FALSE)', 'HLOOKUP(9,A1:E3,3,FALSE)'],
    ] as const)
      expect(evalH(whole, GRID).steps).toBe(evalH(small, GRID).steps);
  });

  test('one step for each node, area, key read, result read, and code unit', () => {
    const grid = { ...across(1, [1, 2, 3]), ...across(2, [10, 20, 30]) };
    // [formula, value, steps], as the first set counts VLOOKUP(2,A1:B3,2,FALSE) and
    // VLOOKUP(2.5,A1:B3,2,TRUE): 5 nodes, 1 area, the keys read, 1 area and 1 cell read.
    const cases: [string, string, number][] = [
      ['HLOOKUP(2,A1:C2,2,FALSE)', '20', 10],
      ['HLOOKUP(2.5,A1:C2,2,TRUE)', '20', 11],
      ['HLOOKUP(2,A1:C2,2)', '20', 10],
    ];
    for (const [text, result, steps] of cases)
      expect([text, evalH(text, grid).value, evalH(text, grid).steps]).toEqual([
        text,
        result,
        steps,
      ]);
    // The same counts as VLOOKUP over the transposed table.
    const tall = { A1: 1, A2: 2, A3: 3, B1: 10, B2: 20, B3: 30 };
    expect(evalH('VLOOKUP(2,A1:B3,2,FALSE)', tall).steps).toBe(10);
    expect(evalH('VLOOKUP(2.5,A1:B3,2,TRUE)', tall).steps).toBe(11);
  });

  test('the step cap stops a call before its work', () => {
    const grid = { ...across(1, [1, 2, 3]), ...across(2, [10, 20, 30]) };
    expect(evalH('HLOOKUP(2,A1:C2,2,FALSE)', grid, { maxRunSteps: 10 }).value).toBe('20');
    expect(evalH('HLOOKUP(2,A1:C2,2,FALSE)', grid, { maxRunSteps: 9 }).value).toBe('limit');
  });

  test('a large array reads its top row in place', () => {
    const cols = 40;
    const top = Array.from({ length: cols }, (_, i) => i + 1).join(',');
    const second = Array.from({ length: cols }, (_, i) => `"v${i + 1}"`).join(',');
    const text = `HLOOKUP(3,{${top};${second}},2,FALSE)`;
    const { value: v, steps } = evalH(text);
    expect(v).toBe('"v3"');
    // The second row adds only the 40 items of the constant. The search reads 3 keys in both.
    const flat = evalH(`HLOOKUP(3,{${top}},1,FALSE)`).steps;
    expect(steps - flat).toBe(cols);
  });

  test('a direct call reads an array with no reference read', () => {
    const counter = new RunCounter(resolveEngineLimits({ maxRunSteps: 100 }));
    const call = HLOOKUP.start(4, {
      kind: 'one',
      counter,
      values: () => {
        throw new Error('an array is never read as a reference');
      },
    });
    const items = [1, 2, 3].map((value) => ({ kind: 'number' as const, value }));
    const args = [
      { kind: 'number', value: 2 },
      { kind: 'array', rows: 1, cols: 3, items },
      { kind: 'number', value: 1 },
      { kind: 'boolean', value: false },
    ] as const;
    args.forEach((arg, i) => call.take(i, arg));
    expect(call.value()).toEqual({ kind: 'number', value: 2 });
    expect(counter.steps).toBe(2);
  });
});

describe('the same results as VLOOKUP over the transposed table (18.17.7.343)', () => {
  test('every lookup, row, and flag of a mixed table', () => {
    // The wide table A1:F3 and its transpose J1:L6.
    const top: MemoryCell[] = [1, 3, 'apple', 'Banana', true, 7];
    const second: (MemoryCell | undefined)[] = ['p', undefined, 'r', 2, false, { error: '#N/A' }];
    const third: MemoryCell[] = [10, 20, 30, 40, 50, 60];
    const cells: Record<string, MemoryCell> = {
      ...across(1, top),
      ...across(2, second),
      ...across(3, third),
    };
    for (let i = 0; i < top.length; i += 1) {
      cells[`J${i + 1}`] = top[i]!;
      if (second[i] !== undefined) cells[`K${i + 1}`] = second[i]!;
      cells[`L${i + 1}`] = third[i]!;
    }
    // A sorted wide table A5:D6 and its transpose J10:K13.
    const sorted = [2, 4, 8, 16];
    sorted.forEach((n, i) => {
      cells[formatCellRef({ row: 4, col: i })] = n;
      cells[formatCellRef({ row: 5, col: i })] = n * 10;
      cells[`J${10 + i}`] = n;
      cells[`K${10 + i}`] = n * 10;
    });
    const lookups = [
      '0',
      '1',
      '2',
      '3',
      '5',
      '7',
      '8',
      '20',
      'TRUE',
      'FALSE',
      '"apple"',
      '"APPLE"',
      '"ban*"',
      '"?pple"',
      '"b"',
      '"z"',
      '"3"',
      'Z9',
      '#N/A',
      '"é"',
    ];
    const flags = ['', ',TRUE', ',FALSE', ',0', ',1', ',"x"'];
    let compared = 0;
    for (const lookup of lookups)
      for (const flag of flags)
        for (const n of ['0', '1', '2', '3', '4', '1.5']) {
          const pairs: [string, string][] = [
            [`HLOOKUP(${lookup},A1:F3,${n}${flag})`, `VLOOKUP(${lookup},J1:L6,${n}${flag})`],
            [`HLOOKUP(${lookup},A5:D6,${n}${flag})`, `VLOOKUP(${lookup},J10:K13,${n}${flag})`],
          ];
          for (const [h, v] of pairs) {
            expect([h, value(h, cells)]).toEqual([h, value(v, cells)]);
            compared += 1;
          }
        }
    expect(compared).toBe(lookups.length * flags.length * 6 * 2);
  });

  test('array tables give the same results as VLOOKUP over the transposed array', () => {
    const wide = '{1,2,3;"a","b","c"}';
    const tall = '{1,"a";2,"b";3,"c"}';
    for (const lookup of ['0', '1', '2.5', '3', '4', '"a"', 'TRUE'])
      for (const flag of ['', ',FALSE'])
        for (const n of ['1', '2', '3']) {
          const h = `HLOOKUP(${lookup},${wide},${n}${flag})`;
          const v = `VLOOKUP(${lookup},${tall},${n}${flag})`;
          expect([h, value(h)]).toEqual([h, value(v)]);
        }
  });
});
