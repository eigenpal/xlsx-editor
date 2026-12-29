/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The matrix family through the evaluator: MDETERM, MINVERSE and MMULT as entries of the
// connected function table (ECMA-376 Part 1, 18.17.7.207, 18.17.7.215, 18.17.7.217 and
// 18.17.2.4). Arrays, references, one value, shapes, values that stop a call, and the work.
import { describe, expect, test } from 'bun:test';
import { entries } from '../index';
import { run, value, whole } from './eval';

/** A 2x2 block at A1:B2, a 3x3 block at D1:F3 (the stated matrix), and probes in column H. */
const CELLS = {
  A1: 3,
  B1: 6,
  A2: 1,
  B2: 1,
  D1: 3,
  E1: 6,
  F1: 1,
  D2: 1,
  E2: 1,
  F2: 0,
  D3: 3,
  E3: 10,
  F3: 2,
  H1: 'x',
  H2: true,
  H3: { error: '#DIV/0!' },
  H4: '2',
} as const;

describe('MDETERM', () => {
  test('a scalar position refuses array results', () => {
    expect([...entries().keys()]).toEqual(['MDETERM', 'MINVERSE', 'MMULT']);
    expect(value('MMULT({1},{1})')).toBe('function-not-calculated MMULT');
    expect(value('MINVERSE({1})')).toBe('function-not-calculated MINVERSE');
  });

  test('the stated examples, a reference, one value as a 1x1 array, and a singular matrix', () => {
    expect(value('MDETERM({3,6,1;1,1,0;3,10,2})')).toBe('1');
    expect(value('MDETERM({3,6;1,1})')).toBe('-3');
    expect(value('MDETERM(D1:F3)', CELLS)).toBe('1');
    expect(value('MDETERM(A1:B2)', CELLS)).toBe('-3');
    expect(value('MDETERM(5)')).toBe('5');
    expect(value('MDETERM(B1)', CELLS)).toBe('6');
    expect(value('MDETERM({1,2;2,4})')).toBe('0');
    // 0.04 - 0.06 = -0.02, to the stated 15 digits.
    expect(Math.abs(Number(value('MDETERM({0.1,0.2;0.3,0.4})')) + 0.02)).toBeLessThanOrEqual(2e-17);
  });

  test('a matrix that is not square is #VALUE!, before its values are read', () => {
    expect(value('MDETERM({1,2,3;4,5,6})')).toBe('#VALUE!');
    expect(value('MDETERM(A1:F3)', CELLS)).toBe('#VALUE!');
    // Not square wins over an error inside it: the shape is stated with no condition.
    expect(value('MDETERM(G1:H4)', CELLS)).toBe('#VALUE!');
    expect(run('MDETERM(A1:F3)', { cells: CELLS }).steps).toBeLessThan(5);
  });

  test('empty cells, text and logical values are unspecified; an error stops the call', () => {
    for (const formula of [
      'MDETERM(A1:C3)',
      'MDETERM(G1:H2)',
      'MDETERM(H1)',
      'MDETERM(H2)',
      'MDETERM(H4)',
      'MDETERM({1,"2";3,4})',
      'MDETERM({1,TRUE;3,4})',
      'MDETERM(TRUE)',
      'MDETERM((A1:B2,D1:E2))',
    ])
      expect([formula, value(formula, CELLS)]).toEqual([
        formula,
        'function-not-calculated MDETERM',
      ]);
    expect(value('MDETERM(H3)', CELLS)).toBe('#DIV/0!');
    expect(value('MDETERM(1/0)')).toBe('#DIV/0!');
    expect(value('MDETERM({1,#N/A;3,4})')).toBe('#N/A');
    expect(value('MDETERM(H2:H3)', { ...CELLS, H2: 4 })).toBe('#VALUE!');
    expect(value('MDETERM(G3:H4)', { ...CELLS, G3: 1, G4: 2, H4: 3 })).toBe('#DIV/0!');
  });

  test('the first empty position ends the walk, so a large area costs only the cells before it', () => {
    const NOT = 'function-not-calculated MDETERM';
    // 100 by 100 positions, two cells: A1, then a cell that is not the next position.
    const corners = run('MDETERM(A1:CV100)', { cells: { A1: 1, CV100: 1 } });
    expect(corners.value).toBe(NOT);
    expect(corners.steps).toBeLessThan(10);
    // The largest square of whole columns has no cell after its first row.
    expect(run('MDETERM(A1:XFD16384)', { cells: CELLS }).steps).toBeLessThan(15);
    // An error after the first empty position is never read.
    expect(value('MDETERM(G2:H3)', { ...CELLS, G2: 1 })).toBe(NOT);
    expect(value('MDETERM(A5:B6)', { A5: 1, A6: { error: '#N/A' } })).toBe(NOT);
  });

  test('a run at its step cap calculates, and one step less is a limit', () => {
    for (const formula of [
      'MDETERM({3,6,1;1,1,0;3,10,2})',
      'INDEX(MINVERSE({3,6,1;1,1,0;3,10,2}),3,1)',
      'INDEX(MMULT({3,6,1;1,1,0},{5,7;4,6;2,5}),1,2)',
      'INDEX(MMULT({0.1,0.2},{0.3;0.4}),1,1)',
    ]) {
      const { steps, value: v } = run(formula);
      expect([formula, v]).not.toEqual([formula, 'limit']);
      expect(run(formula, { limits: { maxRunSteps: steps } }).value).toBe(v);
      expect(run(formula, { limits: { maxRunSteps: steps - 1 } }).value).toBe('limit');
    }
  });
});

describe('MMULT and MINVERSE', () => {
  test('MMULT: the stated example, a reference by an array, shapes and stops', () => {
    const NOT = 'function-not-calculated MMULT';
    expect(whole('MMULT({3,6,1;1,1,0},{5,7;4,6;2,5})')).toBe('2x2: 41 62 9 13');
    expect(whole('MMULT(A1:B2,{1;0})', CELLS)).toBe('2x1: 3 1');
    expect(whole('MMULT({1,2},{1,2})')).toBe('#VALUE!');
    expect(whole('MMULT(2,3)')).toBe('1x1: 6');
    expect(whole('MMULT(H1,2)', CELLS)).toBe(NOT);
    expect(whole('MMULT(H3,2)', CELLS)).toBe('#DIV/0!');
    expect(whole('MMULT({1})')).toBe(NOT);
    // A whole column by one number: the walk ends at its first empty position.
    expect(whole('MMULT(A:A,2)', CELLS)).toBe(NOT);
    expect(run('ZPROBE(MMULT(A:A,2))', { cells: CELLS }).steps).toBeLessThan(15);
  });

  test('MINVERSE: the stated examples, checked by multiplication back to the identity', () => {
    const NOT = 'function-not-calculated MINVERSE';
    expect(whole('MINVERSE(D1:F3)', CELLS)).toBe('3x3: 2 -2 -1 -2 3 1 7 -12 -3');
    const small = run('ZPROBE(MINVERSE({3,6;1,1}))').probed;
    if (small?.kind !== 'array') throw new Error('no inverse');
    const [a, b, c, d] = small.items.map((v) => (v.kind === 'number' ? v.value : NaN));
    // The stated top-left item, -0.333333333, and A times the inverse.
    expect(Math.abs(a! + 1 / 3)).toBeLessThanOrEqual(1e-16);
    expect(
      [3 * a! + 6 * c!, 3 * b! + 6 * d!, a! + c!, b! + d!].map((v) => Math.round(v * 1e12) / 1e12)
    ).toEqual([1, 0, 0, 1]);
    expect(whole('MINVERSE({1,2;2,4})')).toBe(NOT);
    expect(whole('MINVERSE({1,2})')).toBe('#VALUE!');
    expect(whole('MINVERSE(4)')).toBe('1x1: 0.25');
  });
});
