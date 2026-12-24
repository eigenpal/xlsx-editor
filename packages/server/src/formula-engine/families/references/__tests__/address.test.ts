/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ADDRESS (ECMA-376 Part 1, 18.17.7.6) through the connected functions of an evaluation.
import { describe, expect, test } from 'bun:test';
import { evalRef, PROBES, value } from './reference-eval';

const NOT = 'function-not-calculated ADDRESS';

describe('ADDRESS (18.17.7.6)', () => {
  test('the examples of the subclause', () => {
    expect(value('ADDRESS(5,7,1)')).toBe('"$G$5"');
    expect(value('ADDRESS(5,7,2)')).toBe('"G$5"');
    expect(value('ADDRESS(5,7,3)')).toBe('"$G5"');
    expect(value('ADDRESS(5,7,4)')).toBe('"G5"');
    expect(value('ADDRESS(5,7,,,"Sheet1")')).toBe('"Sheet1!$G$5"');
    expect(value('ADDRESS(5,7,1,FALSE)')).toBe('"R5C7"');
    expect(value('ADDRESS(5,7,2,FALSE)')).toBe('"R5C[7]"');
    expect(value('ADDRESS(5,7,3,FALSE)')).toBe('"R[5]C7"');
    expect(value('ADDRESS(5,7,4,FALSE)')).toBe('"R[5]C[7]"');
  });

  test('an omitted or empty optional argument takes its omitted value', () => {
    for (const text of [
      'ADDRESS(5,7)',
      'ADDRESS(5,7,)',
      'ADDRESS(5,7,1)',
      'ADDRESS(5,7,1,)',
      'ADDRESS(5,7,1,TRUE)',
      'ADDRESS(5,7,1,TRUE,)',
    ])
      expect(value(text)).toBe('"$G$5"');
    // row-number and col-number cannot be empty.
    expect(value('ADDRESS(,7)')).toBe(NOT);
  });

  test('numbers convert by the value rules, with the integer part', () => {
    expect(value('ADDRESS(Z2,7)', PROBES)).toBe('"$G$1"');
    expect(value('ADDRESS(Z3,7)', PROBES)).toBe('"$G$2"');
    expect(value('ADDRESS(Z4,7)', PROBES)).toBe('#VALUE!');
    // A row, a column or a type with two integer parts is not calculated.
    for (const args of ['(0.7+0.1)*10,7', '7,(0.7+0.1)*10', '5,7,(0.7+0.1)*10-5'])
      expect(value(`ADDRESS(${args})`)).toBe('function-not-calculated ADDRESS');
    expect(value('ADDRESS(5,Z2)', PROBES)).toBe('"$A$5"');
    expect(value('ADDRESS(5,Z3)', PROBES)).toBe('"$B$5"');
    expect(value('ADDRESS(5,7,Z3)', PROBES)).toBe('"G$5"');
    expect(value('ADDRESS(5.9,7.9)')).toBe('"$G$5"');
    expect(value('ADDRESS("1.5",7)')).toBe('text-conversion');
    // A range where one value is expected meets the formula row: Y2 = 2.
    expect(value('ADDRESS(Y1:Y3,7)', PROBES)).toBe('"$G$2"');
    expect(value('ADDRESS(5,Y1:Y3)', PROBES)).toBe('"$B$5"');
  });

  test('a position below 1 and a ref-type outside 1 to 4 are #NUM!', () => {
    expect(value('ADDRESS(0,1)')).toBe('#NUM!');
    expect(value('ADDRESS(1,0)')).toBe('#NUM!');
    expect(value('ADDRESS(-0.5,1)')).toBe('#NUM!');
    expect(value('ADDRESS(Z1,7)', PROBES)).toBe('#NUM!');
    expect(value('ADDRESS(5,7,0)')).toBe('#NUM!');
    expect(value('ADDRESS(5,7,5)')).toBe('#NUM!');
    expect(value('ADDRESS(5,7,Z1)', PROBES)).toBe('#NUM!');
    expect(value('ADDRESS(5,7,4.9)')).toBe('"G5"');
  });

  test('the last cell of the grid, and no column name past it', () => {
    expect(value('ADDRESS(1048576,16384)')).toBe('"$XFD$1048576"');
    expect(value('ADDRESS(1048576,16384,4,FALSE)')).toBe('"R[1048576]C[16384]"');
    expect(value('ADDRESS(1048577,1)')).toBe(NOT);
    expect(value('ADDRESS(1,16385)')).toBe(NOT);
    const huge = evalRef('ADDRESS(1,1E+300)');
    expect(huge.value).toBe(NOT);
    expect(huge.steps).toBeLessThan(10);
  });

  test('the flag is a logical value', () => {
    expect(value('ADDRESS(5,7,1,Z1)', PROBES)).toBe('"R5C7"');
    expect(value('ADDRESS(5,7,1,Z2)', PROBES)).toBe('"$G$5"');
    expect(value('ADDRESS(5,7,1,0)')).toBe('"R5C7"');
    expect(value('ADDRESS(5,7,1,2)')).toBe('"$G$5"');
    expect(value('ADDRESS(5,7,1,Z3)', PROBES)).toBe('text-conversion');
    expect(value('ADDRESS(5,7,1,Z4)', PROBES)).toBe('text-conversion');
  });

  test('sheet names', () => {
    expect(value('ADDRESS(5,7,1,TRUE,"Sheet1")')).toBe('"Sheet1!$G$5"');
    expect(value('ADDRESS(5,7,1,FALSE,"Sheet1")')).toBe('"Sheet1!R5C7"');
    expect(value('ADDRESS(5,7,1,TRUE,"x")')).toBe('"x!$G$5"');
    expect(value('ADDRESS(5,7,1,TRUE,"_a1")')).toBe('"_a1!$G$5"');
    expect(value('ADDRESS(5,7,1,TRUE,"a b")')).toBe(`"'a b'!$G$5"`);
    expect(value(`ADDRESS(5,7,1,TRUE,"it's")`)).toBe(`"'it''s'!$G$5"`);
    expect(value('ADDRESS(5,7,1,TRUE,2)')).toBe(`"'2'!$G$5"`);
    expect(value('ADDRESS(5,7,1,TRUE,Z3)', PROBES)).toBe(`"'2'!$G$5"`);
    // 18.17.7.6 states a result for an omitted name. A name of length 0 is not omitted.
    expect(value('ADDRESS(5,7,1,TRUE,"")')).toBe(NOT);
    expect(value('ADDRESS(5,7,1,FALSE,"")')).toBe(NOT);
    expect(value('ADDRESS(5,7,1,TRUE,Z1)', PROBES)).toBe(NOT);
    expect(value('ADDRESS(5,7,1,TRUE,Z2)', PROBES)).toBe('text-conversion');
    expect(value('ADDRESS(5,7,1,TRUE,1.5)')).toBe('text-conversion');
  });

  test('a sheet name with no stated form is not calculated', () => {
    for (const name of ['A1', 'xfd9', 'R', 'C', 'RC', 'R1C1', 'r2', 'TRUE', 'false'])
      expect(value(`ADDRESS(5,7,1,TRUE,"${name}")`)).toBe(NOT);
    for (const name of ['x!y', 'a:b', 'a-b', "'a", "a'", 'D\u00e9j\u00e0'])
      expect(value(`ADDRESS(5,7,1,TRUE,"${name}")`)).toBe(NOT);
  });

  test('an unsupported argument stops first, then the leftmost error', () => {
    const cells = { ...PROBES, A1: { f: 'X()' } };
    const formula = evalRef('ADDRESS(1/0,A1)', cells);
    expect(formula.value).toBe('input-not-calculated A1');
    expect(formula.events).toEqual(['A1']);
    expect(value('ADDRESS(Z5,1/0)', PROBES)).toBe('#N/A');
    expect(value('ADDRESS(5,7,1,TRUE,Z5)', PROBES)).toBe('#N/A');
    expect(value('ADDRESS(5,7,Z4,TRUE,Z5)', PROBES)).toBe('#N/A');
  });

  test('the call reads no cell other than its arguments', () => {
    const r = evalRef('ADDRESS(Y2,7)', PROBES);
    expect(r.value).toBe('"$G$2"');
    expect(r.reads).toEqual(['Y2']);
  });

  test('each code unit of the sheet name counts, and a long name reaches the cap', () => {
    const short = evalRef('ADDRESS(5,7,1,TRUE,"S")');
    const long = evalRef('ADDRESS(5,7,1,TRUE,"Sheet1")');
    // The name is scanned once and written once.
    expect(long.steps - short.steps).toBe(10);
    const name = 'a'.repeat(5000);
    expect(evalRef('ADDRESS(5,7,1,TRUE,A1)', { A1: name }).value).toBe(`"${name}!$G$5"`);
    expect(
      evalRef('ADDRESS(5,7,1,TRUE,A1)', { A1: name }, { limits: { maxRunSteps: 4000 } }).value
    ).toBe('limit');
  });
});
