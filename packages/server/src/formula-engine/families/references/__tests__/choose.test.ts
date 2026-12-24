/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// CHOOSE (ECMA-376 Part 1, 18.17.7.39) through the connected functions of an evaluation.
import { describe, expect, test } from 'bun:test';
import { column, evalRef, GRID, PROBES, value } from './reference-eval';

describe('CHOOSE (18.17.7.39)', () => {
  test('the examples of the subclause', () => {
    const week = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
    const cells = { E7: 2, F7: week[0]!, G7: week[1]!, H7: week[2]!, I7: week[3]! };
    expect(value('CHOOSE(E7,F7,G7,H7,I7,J7,K7,L7)', cells)).toBe('"Monday"');
    const sums = { E1: 2, F20: 1, G20: 2, H20: 10, J24: 20 };
    expect(value('SUM(CHOOSE(E1,F20:G20,H20:J24))', sums)).toBe('30');
    expect(value('SUM(CHOOSE(1,F20:G20,H20:J24))', sums)).toBe('3');
  });

  test('index converts by the value rules, with the integer part', () => {
    expect(value('CHOOSE(2,"a","b","c")')).toBe('"b"');
    expect(value('CHOOSE(Z2,"a","b","c")', PROBES)).toBe('"a"');
    expect(value('CHOOSE(Z3,"a","b","c")', PROBES)).toBe('"b"');
    expect(value('CHOOSE(Z4,"a","b","c")', PROBES)).toBe('#VALUE!');
    expect(value('CHOOSE(Z5,"a","b","c")', PROBES)).toBe('#N/A');
    expect(value('CHOOSE(Y1:Y3,"a","b","c")', PROBES)).toBe('"b"');
    expect(value('CHOOSE(2.9,"a","b","c")')).toBe('"b"');
    // (0.7+0.1)*10-5 is 2.999999999999999, which is 3 at 15 significant digits.
    expect(value('CHOOSE((0.7+0.1)*10-5,"a","b","c")')).toBe('function-not-calculated CHOOSE');
    expect(value('CHOOSE("1.5","a","b")')).toBe('text-conversion');
  });

  test('an index outside 1 to n is #VALUE!', () => {
    expect(value('CHOOSE(Z1,"a","b","c")', PROBES)).toBe('#VALUE!');
    expect(value('CHOOSE(0,"a","b","c")')).toBe('#VALUE!');
    expect(value('CHOOSE(0.9,"a")')).toBe('#VALUE!');
    expect(value('CHOOSE(-1,"a","b","c")')).toBe('#VALUE!');
    expect(value('CHOOSE(4,"a","b","c")')).toBe('#VALUE!');
    expect(value('CHOOSE(1E+300,"a")')).toBe('#VALUE!');
  });

  test('the selected argument keeps its value', () => {
    expect(value('CHOOSE(2,"a",Z1,"c")', PROBES)).toBe('0');
    expect(value('CHOOSE(2,"a",Z2,"c")', PROBES)).toBe('TRUE');
    expect(value('CHOOSE(2,"a",Z3,"c")', PROBES)).toBe('"2"');
    expect(value('CHOOSE(2,"a",Z5,"c")', PROBES)).toBe('#N/A');
    expect(value('CHOOSE(1,Z1)', PROBES)).toBe('0');
    expect(value('CHOOSE(2,1/0,2)')).toBe('2');
    expect(value('CHOOSE(1,1/0,2)')).toBe('#DIV/0!');
    // A range where one value is expected meets the formula row: Y2.
    expect(value('CHOOSE(2,"a",Y1:Y3,"c")', PROBES)).toBe('2');
    expect(value('SUM(CHOOSE(2,A1:A2,A1:A5))', GRID)).toBe('25');
  });

  test('an argument that is not selected is never evaluated or read', () => {
    const cells = { ...PROBES, A1: { f: 'X()' }, B1: 7 };
    const r = evalRef('CHOOSE(2,A1,B1,Z5,1/0)', cells);
    expect(r.value).toBe('7');
    expect(r.events).toEqual([]);
    expect(r.reads).toEqual(['B1']);
    const lazy = evalRef('CHOOSE(1,B1,SUM(C1:C1048576))', { B1: 3, C5: 'unknown' });
    expect(lazy.value).toBe('3');
    expect(lazy.reads).toEqual(['B1']);
    expect(lazy.calls.cells).toBe(0);
    // A dynamic reference in a branch that is not selected is never opened.
    expect(value('CHOOSE(1,4,INDIRECT("A1"))')).toBe('4');
  });

  test('an empty argument may be present; a selected empty argument is not calculated', () => {
    expect(value('CHOOSE(1,"a",,"c")')).toBe('"a"');
    expect(value('CHOOSE(3,"a",,"c")')).toBe('"c"');
    expect(value('CHOOSE(2,"a",,"c")')).toBe('function-not-calculated CHOOSE');
    expect(value('CHOOSE(,"a")')).toBe('function-not-calculated CHOOSE');
  });

  test('an array index gives its first element; in several values it is an array operation', () => {
    expect(value('CHOOSE({2,1},"a","b")')).toBe('"b"');
    expect(value('SUM(CHOOSE({1,2},1,2))')).toBe('outside-subset array-operation');
    expect(value('SUM(CHOOSE(A1:A2,1,2))', column([1, 2]))).toBe('outside-subset array-operation');
  });

  test('a text index counts each code unit and reaches the cap', () => {
    const digits = '1'.padStart(3000, '0');
    expect(evalRef('CHOOSE(A1,"a")', { A1: digits }).value).toBe('"a"');
    expect(evalRef('CHOOSE(A1,"a")', { A1: digits }, { limits: { maxRunSteps: 2000 } }).value).toBe(
      'limit'
    );
  });
});
