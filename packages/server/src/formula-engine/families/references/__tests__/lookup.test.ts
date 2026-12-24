/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// LOOKUP (ECMA-376 Part 1, 18.17.7.202) through the connected functions of an evaluation.
import { describe, expect, test } from 'bun:test';
import { column, evalRef, GRID, value } from './reference-eval';

const NOT = 'function-not-calculated LOOKUP';

describe('LOOKUP (18.17.7.202)', () => {
  test('the examples of the subclause', () => {
    const cells = {
      ...column(['Frequency', 4.14, 4.19, 5.17, 5.77, 6.39]),
      ...column(['Color', 'red', 'orange', 'yellow', 'green', 'blue'], 'B'),
    };
    expect(value('LOOKUP(4.19,A2:A6,B2:B6)', cells)).toBe('"orange"');
    expect(value('LOOKUP(5,A2:A6,B2:B6)', cells)).toBe('"orange"');
    expect(value('LOOKUP(7.66,A2:A6,B2:B6)', cells)).toBe('"blue"');
    expect(value('LOOKUP("C",{"a","b","c","d";1,2,3,4})')).toBe('3');
    expect(value('LOOKUP("bump",{"a",1;"b",2;"c",3})')).toBe('2');
  });

  test('the vector form', () => {
    expect(value('LOOKUP(5,A1:A5,B1:B5)', GRID)).toBe('"a"');
    expect(value('LOOKUP(4,A1:A5,B1:B5)', GRID)).toBe('"b"');
    expect(value('LOOKUP(100,A1:A5,B1:B5)', GRID)).toBe('"c"');
    expect(value('LOOKUP(9,A1:A5,B1:B5)', GRID)).toBe('"c"');
    expect(value('LOOKUP(1,A1:A5,B1:B5)', GRID)).toBe('"a"');
    // The vectors can have different orientations.
    expect(value('LOOKUP(5,A1:A5,A9:E9)', GRID)).toBe('"c"');
    expect(value('LOOKUP(6,A8:E8,B1:B5)', GRID)).toBe('"a"');
    // A range where one value is expected meets the formula row: Y2 = 2.
    expect(value('LOOKUP(Y1:Y3,A1:A5,B1:B5)', GRID)).toBe('"a"');
    expect(value('LOOKUP(Z3+0,A1:A5,B1:B5)', GRID)).toBe('"a"');
  });

  test('the array form searches the longer side and gives the last row or column', () => {
    expect(value('LOOKUP(5,A1:A5)', GRID)).toBe('5');
    expect(value('LOOKUP("c",{"a","b","c";1,2,3})')).toBe('3');
    expect(value('LOOKUP(2,{1,10;2,20})')).toBe('20');
    expect(value('LOOKUP(7,A8:E9)', GRID)).toBe('"d"');
    expect(value('LOOKUP(4,A1:B5)', GRID)).toBe('"b"');
    // One value is a 1x1 array (18.17.2.4).
    expect(value('LOOKUP(2,1)')).toBe('1');
    expect(value('LOOKUP(0,1)')).toBe('#N/A');
  });

  test('a lookup value below every key is #N/A; an empty one is the text ""', () => {
    expect(value('LOOKUP(0,A1:A5,B1:B5)', GRID)).toBe('#N/A');
    expect(value('LOOKUP(Z1,A1:A5,B1:B5)', GRID)).toBe('#N/A');
    expect(value('LOOKUP(Z1,{"a","b"})')).toBe('#N/A');
  });

  test('a key and a lookup value that are equal at 15 digits only are not calculated', () => {
    // 0.1+0.2 is 0.30000000000000004. `Doubles!A2` of the committed cases reads it as 0.3.
    const cells = { ...column([0.1, 0.1 + 0.2, 0.5]), ...column(['a', 'b', 'c'], 'B') };
    expect(value('LOOKUP(0.3,A1:A3,B1:B3)', cells)).toBe(NOT);
    expect(value('LOOKUP(0.3,A1:B3)', cells)).toBe(NOT);
    // The lookup value is above the key in one reading and equal in the other: one result.
    expect(value('LOOKUP(0.1+0.2,{0.1,1;0.3,2;0.5,3})')).toBe('2');
    // The other keys decide.
    expect(value('LOOKUP(0.2,A1:A3,B1:B3)', cells)).toBe('"a"');
    expect(value('LOOKUP(0.4,A1:A3,B1:B3)', cells)).toBe('"b"');
    expect(value('LOOKUP(0.5,A1:A3,B1:B3)', cells)).toBe('"c"');
    // Two keys side by side are ascending in one reading only.
    const pair = { ...column([0.3, 0.1 + 0.2, 0.5]), ...column(['a', 'b', 'c'], 'B') };
    expect(value('LOOKUP(0.5,A1:A3,B1:B3)', pair)).toBe(NOT);
  });

  test('texts compare by their ASCII upper case', () => {
    expect(value('LOOKUP("C",A9:E9,A8:E8)', GRID)).toBe('5');
    expect(value('LOOKUP("cz",A9:E9,A8:E8)', GRID)).toBe('5');
    expect(value('LOOKUP("Zebra",A9:E9)', GRID)).toBe('"e"');
  });

  test('keys that are not strictly ascending numbers or texts of the lookup type', () => {
    // A logical lookup value, and keys of another type than the lookup value.
    expect(value('LOOKUP(Z2,A1:A5,B1:B5)', GRID)).toBe('unsorted-lookup');
    expect(value('LOOKUP(Z3,A1:A5,B1:B5)', GRID)).toBe('unsorted-lookup');
    expect(value('LOOKUP(Z4,A1:A5,B1:B5)', GRID)).toBe('unsorted-lookup');
    // Keys out of order, a repeated key, and an empty cell between keys.
    expect(value('LOOKUP("C",B1:B5)', GRID)).toBe('unsorted-lookup');
    expect(value('LOOKUP(3,{1,3,3},{1,2,3})')).toBe(NOT);
    expect(value('LOOKUP(3,{1,3,3;4,5,6})')).toBe('unsorted-lookup');
    expect(value('LOOKUP(3,A1:A3,B1:B3)', column([1, undefined, 5]))).toBe('unsorted-lookup');
    // Empty cells before and after the keys are skipped.
    expect(value('LOOKUP(4,A1:A5,B1:B5)', { ...column([undefined, 2, 4]), B3: 'x' })).toBe('"x"');
    expect(value('LOOKUP(4,A1:A3,B1:B3)', { A1: 1, A2: true, A3: 3 })).toBe('unsorted-lookup');
  });

  test('text outside ASCII letters, digits and spaces depends on the locale', () => {
    expect(value('LOOKUP("\u00e9",A9:E9)', GRID)).toBe('text-locale');
    expect(value('LOOKUP("b",A1:A2)', column(['a', 'b-c']))).toBe('text-locale');
  });

  test('forms with no stated result are not calculated', () => {
    expect(value('LOOKUP(5,A1:A5,B1:B4)', GRID)).toBe(NOT);
    expect(value('LOOKUP(5,A1:B5,C1:C5)', GRID)).toBe(NOT);
    expect(value('LOOKUP(5,A1:A5,A1:B5)', GRID)).toBe(NOT);
    expect(value('LOOKUP(5,{1,3},{"a","b"})')).toBe(NOT);
    expect(value('LOOKUP(5,A1:A2,{"a","b"})', GRID)).toBe(NOT);
    expect(value('LOOKUP(5,(A1:A2,A3:A5))', GRID)).toBe(NOT);
    expect(value('LOOKUP(5,(A1:A2,A3:A4),B1:B4)', GRID)).toBe(NOT);
    expect(value('LOOKUP(5,A1:A5,)', GRID)).toBe(NOT);
  });

  test('the empty result cell is the number 0', () => {
    expect(value('LOOKUP(3,A1:A3,C1:C3)', { ...column([1, 3, 5]), C1: 'x' })).toBe('0');
    expect(value('LOOKUP(3,A1:A3,C1:C3)&""', { ...column([1, 3, 5]), C1: 'x' })).toBe('"0"');
  });

  test('an unsupported argument stops first, then the leftmost error', () => {
    expect(value('LOOKUP(Z5,A1:A5,B1:B5)', GRID)).toBe('#N/A');
    expect(value('LOOKUP(1/0,Missing!A1:A5)', GRID)).toBe('#DIV/0!');
    expect(value('LOOKUP(1,Missing!A1:A5)', GRID)).toBe('#REF!');
    const cells = { ...GRID, Z6: { f: 'X()' } };
    expect(evalRef('LOOKUP(1/0,A1:A5,Z6)', cells).value).toBe('#DIV/0!');
    const key = evalRef('LOOKUP(Z6,A1:A5,B1:B5)', cells);
    expect(key.value).toBe('input-not-calculated Z6');
    expect(key.events).toEqual(['Z6']);
  });

  test('a formula key or result is an input when it is read', () => {
    const keys = evalRef('LOOKUP(4,A1:A3,B1:B3)', { A1: 1, A2: { f: 'X()' }, A3: 5 });
    expect(keys.value).toBe('input-not-calculated A2');
    expect(keys.events).toEqual(['A2']);
    const result = evalRef('LOOKUP(4,A1:A3,B1:B3)', { ...column([1, 3, 5]), B2: { f: 'X()' } });
    expect(result.value).toBe('input-not-calculated B2');
    // The result line reads one cell only.
    const other = evalRef('LOOKUP(1,A1:A3,B1:B3)', { ...column([1, 3, 5]), B2: { f: 'X()' } });
    expect(other.value).toBe('0');
    expect(other.events).toEqual([]);
  });

  test('sparse reads: the existing keys and one result cell', () => {
    const cells = { ...column([1, 3, 5, 7, 9]), ...column(['a', 'b', 'a', 'b', 'c'], 'B') };
    const r = evalRef('LOOKUP(6,A:A,B:B)', cells);
    expect(r.value).toBe('"a"');
    expect(r.reads).toEqual(['A1:A1048576', 'B3']);
    // Five keys and one result: no read past the existing cells of the column.
    expect(r.calls.positions).toBe(6);
    expect(r.steps).toBeLessThan(40);
  });

  test('a long text key counts each code unit and reaches the cap', () => {
    const cells = column(['a'.repeat(3000), 'b'.repeat(3000)]);
    expect(evalRef('LOOKUP("b",A1:A2)', cells).value).toBe(`"${'a'.repeat(3000)}"`);
    expect(evalRef('LOOKUP("b",A1:A2)', cells, { limits: { maxRunSteps: 3000 } }).value).toBe(
      'limit'
    );
  });
});
