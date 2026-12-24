/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// SUMPRODUCT (18.17.7.309), SUMX2MY2 (18.17.7.311), SUMX2PY2 (18.17.7.312) and SUMXMY2
// (18.17.7.313). Expected values are literals: the subclause examples and hand sums.
import { describe, expect, test } from 'bun:test';
import { GRID, run, value } from './reduce-eval';

describe('SUMPRODUCT', () => {
  test('gives the subclause examples', () => {
    expect(value('SUMPRODUCT({2,3})')).toBe('5');
    expect(value('SUMPRODUCT({2,3},{4,5})')).toBe('23');
    expect(value('SUMPRODUCT({2,3},{4,5},{2,2})')).toBe('46');
    expect(value('SUMPRODUCT({2,3;4,5},{2,2;3,4})')).toBe('42');
  });

  test('counts the numbers of the grid', () => {
    expect(value('SUMPRODUCT({1,2},{3,4})', GRID)).toBe('11');
    expect(value('SUMPRODUCT(A1:A5)', GRID)).toBe('25');
    // A text element is 0.
    expect(value('SUMPRODUCT(A1:A5,B1:B5)', GRID)).toBe('0');
    expect(value('SUMPRODUCT(C1:D2,C1:D2)', GRID)).toBe('47');
  });

  test('treats every element that is not a number as 0, as the subclause states', () => {
    // Z2 holds TRUE, which counts as 0.
    expect(value('SUMPRODUCT(Y1:Y3,Z1:Z3)', GRID)).toBe('0');
    expect(value('SUMPRODUCT({1,2},{TRUE,"3"})')).toBe('0');
    // An array and a reference of one shape pair by position.
    expect(value('SUMPRODUCT(A1:A3,{2;0;1})', GRID)).toBe('7');
  });

  test('is #NUM! for arguments of other dimensions, as the subclause states', () => {
    expect(value('SUMPRODUCT({1,2},{1,2,3})')).toBe('#NUM!');
    expect(value('SUMPRODUCT({1,2},{1;2})')).toBe('#NUM!');
    expect(value('SUMPRODUCT(A1:A5,A8:E8)', GRID)).toBe('#NUM!');
  });

  test('refuses an input without evidence, and stops at an error argument', () => {
    expect(value('SUMPRODUCT(3)')).toBe('function-not-calculated SUMPRODUCT');
    expect(value('SUMPRODUCT((A1,A2))', GRID)).toBe('function-not-calculated SUMPRODUCT');
    expect(value('SUMPRODUCT({1,#N/A})')).toBe('function-not-calculated SUMPRODUCT');
    expect(value('SUMPRODUCT(A4:A5,{1;1})', { A4: 1, A5: { error: '#DIV/0!' } })).toBe(
      'function-not-calculated SUMPRODUCT'
    );
    expect(value('SUMPRODUCT(#N/A,{1})')).toBe('#N/A');
    // The first argument that stops ends the call: the shape of a later one is never read.
    expect(value('SUMPRODUCT({1,2},#REF!,{1,2,3})')).toBe('#REF!');
    expect(value('SUMPRODUCT({1E300},{1E300})')).toBe('#NUM!');
  });
});

/** Cases of the three two-array sums, with values by hand from their formulas. */
const PAIRS: readonly (readonly [string, readonly string[]])[] = [
  // formula, then SUMX2MY2, SUMX2PY2, SUMXMY2
  ['{1,2},{3,4}', ['-20', '30', '8']],
  // The SUMX2MY2 example of the subclause states 55; its own formula gives -55.
  ['{2,3,9,1,8,7,5},{6,5,11,7,5,4,4}', ['-55', '521', '79']],
  ['{2,3,9;1,8,7},{6,5,11;7,5,4}', ['-64', '480', '78']],
  ['A1:A5,A1:A5', ['0', '330', '0']],
  ['C1:D2,C1:D2', ['0', '94', '0']],
  // A pair with a text element is ignored: the subclause states that such elements are ignored.
  ['B1:B2,A1:A2', ['0', '0', '0']],
  // Logical values, such as TRUE of Z2, and empty cells are ignored.
  ['Y1:Y3,Z1:Z3', ['0', '0', '0']],
];
const NAMES = ['SUMX2MY2', 'SUMX2PY2', 'SUMXMY2'] as const;

describe('SUMX2MY2, SUMX2PY2 and SUMXMY2', () => {
  for (const [args, want] of PAIRS)
    test(`give the stated values of (${args})`, () => {
      NAMES.forEach((name, i) => expect(value(`${name}(${args})`, GRID)).toBe(want[i]!));
    });

  test('give the subclause examples', () => {
    expect(value('SUMX2PY2({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})')).toBe('521');
    expect(value('SUMX2PY2({2,3,9;1,8,7},{6,5,11;7,5,4})')).toBe('480');
    expect(value('SUMXMY2({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})')).toBe('79');
    expect(value('SUMXMY2({2,3,9;1,8,7},{6,5,11;7,5,4})')).toBe('78');
    expect(value('SUMX2MY2({2,3,9;1,8,7},{6,5,11;7,5,4})')).toBe('-64');
  });

  test('refuse inputs without evidence', () => {
    for (const name of NAMES) {
      const refused = `function-not-calculated ${name}`;
      // A different number of values: the subclauses leave the result unspecified.
      expect(value(`${name}({1,2},{1,2,3})`)).toBe(refused);
      expect(value(`${name}(A1:A5,A1:A4)`, GRID)).toBe(refused);
      // The same count of values in another shape.
      expect(value(`${name}({1,2},{1;2})`)).toBe(refused);
      expect(value(`${name}(2,3)`)).toBe(refused);
      expect(value(`${name}({1,#N/A},{1,2})`)).toBe(refused);
      expect(value(`${name}((A1,A2),A1:A2)`, GRID)).toBe(refused);
      expect(value(`${name}(#N/A,{1})`)).toBe('#N/A');
    }
  });

  test('are #NUM! past the double range', () => {
    expect(value('SUMX2PY2({1E200},{1})')).toBe('#NUM!');
    expect(value('SUMX2MY2({1E200},{0})')).toBe('#NUM!');
    expect(value('SUMX2MY2({1E200},{1E200})')).toBe('0');
    expect(value('SUMXMY2({1E200},{-1E200})')).toBe('#NUM!');
  });
});

describe('the work of a positional reduction', () => {
  test('reads the existing cells of whole columns, never the size of the area', () => {
    const cells = { A1: 2, A1048576: 3, B1: 5, B1048576: 7 };
    const sum = run('SUMPRODUCT(A:A,B:B)', cells);
    expect(sum.value).toBe('31');
    expect(sum.steps).toBeLessThan(30);
    const pair = run('SUMXMY2(A:A,B:B)', cells);
    expect(pair.value).toBe('25');
    expect(pair.steps).toBeLessThan(30);
  });

  test('counts one step for each pairing of a position', () => {
    const one = run('SUMPRODUCT({1,2,3})').steps;
    const two = run('SUMPRODUCT({1,2,3},{1,2,3})').steps;
    const three = run('SUMPRODUCT({1,2,3},{1,2,3},{1,2,3})').steps;
    // Each argument reads three elements; each added argument pairs three positions.
    expect(two - one).toBe(three - two);
    expect(two - one).toBeGreaterThanOrEqual(6);
  });

  test('counts one step for each pair of the two-list functions', () => {
    // SUMSQ gives the cost to build and read one list; two lists, then one step per pair.
    const list = run('SUMSQ({1,2,3})').steps - run('SUMSQ({1})').steps;
    for (const name of ['SUMX2MY2', 'SUMX2PY2', 'SUMXMY2']) {
      const one = run(`${name}({1},{1})`).steps;
      const three = run(`${name}({1,2,3},{1,2,3})`).steps;
      expect(three - one).toBe(2 * list + 2);
    }
  });

  test('stops at the step cap with no part of a result', () => {
    const cells: Record<string, number> = {};
    for (let i = 1; i <= 40; i += 1) {
      cells[`A${i}`] = 1;
      cells[`B${i}`] = 1;
    }
    for (const f of ['SUMPRODUCT(A1:A40,B1:B40)', 'SUMX2PY2(A1:A40,B1:B40)'])
      expect(value(f, cells, { limits: { maxRunSteps: 30 } })).toBe('limit');
    expect(value('SUMPRODUCT(A1:A40,B1:B40)', cells)).toBe('40');
  });
});
