/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.7.217, 18.17.7.166 and 18.17.7.306.
// An array in x:f (CT_CellFormula, 18.3.1.40) can have a single consumer.
import { expect, test } from 'bun:test';
import { formatCellRef } from '@xlsx-editor.dev/core/store';
import { run, value } from './eval';
import type { MemoryCell } from '../../../__tests__/memory-source';

test('one item and the sum of a 256 by 256 product fit in a normal calculation', () => {
  const n = 256;
  const last = formatCellRef({ row: n - 1, col: n - 1 });
  const arg = `MMULT(A1:${last},A1:${last})`;
  const cells: Record<string, MemoryCell> = {};
  for (let row = 0; row < n; row += 1)
    for (let col = 0; col < n; col += 1) cells[formatCellRef({ row, col })] = row + col + 2;
  const s = (n * (n + 1)) / 2;
  const q = (n * (n + 1) * (2 * n + 1)) / 6;
  const item = run(`INDEX(${arg},2,${n})`, { cells });
  expect(item.value).toBe(String(n * 2 * n + (2 + n) * s + q));
  const total = run(`SUM(${arg})`, { cells });
  expect(total.value).toBe(String(3 * n * s * s + n * n * q));
  for (const result of [item, total]) {
    expect(result.steps).toBeGreaterThanOrEqual(2 * n * n);
    expect(result.steps).toBeLessThan(200_000);
  }
});

test('a single answer still checks the other rows, the dimensions and gaps', () => {
  const values = { A1: 2, A2: 3, A3: 5, B1: 7, B2: 9, B3: 6 };
  const product = 'MMULT(A1:B3,A1:B2)';
  expect(value(`INDEX(${product},2,1)`, values)).toBe('33');
  expect(value(`INDEX(${product},4,1)`, values)).toBe('#REF!');
  expect(value(`INDEX(${product},1,1)`, { ...values, B3: { error: '#N/A' } })).toBe('#N/A');
  expect(value('INDEX(MMULT(A1:B3,A1:B3),1,1)', values)).toBe('#VALUE!');
  expect(value('SUM(MMULT(A1:B4,A1:B2))', values)).toBe('function-not-calculated MMULT');
});

const side = 512;
const outer = 'MMULT(A1:A512,B1:SS1)';
function inputs() {
  const cells: Record<string, MemoryCell> = {};
  for (let i = 0; i < side; i += 1) {
    cells[formatCellRef({ row: i, col: 0 })] = i % 2 === 0 ? -3 : 2;
    cells[formatCellRef({ row: 0, col: i + 1 })] = i + 1;
  }
  return cells;
}

test('a direct consumer of a wide product keeps only the whole-number answer', () => {
  const cells = inputs();
  const sum = -(side / 2) * ((side * (side + 1)) / 2);
  expect(value(`SUM(${outer})`, cells)).toBe(String(sum));
  expect(value(`INDEX(${outer},511,512)`, cells)).toBe('-1536');
  expect(value(`INDEX(${outer},512,512)`, cells)).toBe('1024');
  expect(value(`INDEX(${outer},513,512)`, cells)).toBe('#REF!');
  expect(value(`ROUND(SUM(${outer}),0)`, cells)).toBe(String(sum));
  const { steps } = run(`SUM(${outer})`, { cells });
  expect(run(`SUM(${outer})`, { cells, limits: { maxRunSteps: steps } }).value).toBe(String(sum));
  expect(run(`SUM(${outer})`, { cells, limits: { maxRunSteps: steps - 1 } }).value).toBe('limit');
});

test('a projection does not cross another call, a list, a selector expression or an array operation', () => {
  const cells = inputs();
  for (const formula of [
    `SUM(${outer},1)`,
    `SUM(IF(TRUE,${outer}))`,
    `SUM(INDEX(${outer},0,1))`,
    `INDEX(${outer},1,1+1)`,
    `INDEX(${outer},1,1,1)`,
    `MAX(${outer})`,
  ])
    expect([formula, value(formula, cells)]).toEqual([formula, 'limit']);
});

test('every retained and discarded input still determines whether the product is valid', () => {
  const cells = inputs();
  for (const formula of [`SUM(${outer})`, `INDEX(${outer},1,1)`]) {
    expect(value(formula, { ...cells, A512: { error: '#N/A' } })).toBe('#N/A');
    expect(value(formula, { ...cells, SS1: { error: '#REF!' } })).toBe('#REF!');
    expect(value(formula, { ...cells, SS1: '2' })).toBe('function-not-calculated MMULT');
    expect(value(formula, { ...cells, SS1: false })).toBe('function-not-calculated MMULT');
    expect(value(formula, { ...cells, SS1: 1.25 })).toBe('limit');
    expect(value(formula, { ...cells, SS1: Number.MAX_SAFE_INTEGER })).toBe('limit');
    delete cells.A511;
    expect(value(formula, cells)).toBe('function-not-calculated MMULT');
    cells.A511 = -3;
  }
});
