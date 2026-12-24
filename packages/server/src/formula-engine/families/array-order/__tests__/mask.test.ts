/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Each arithmetic and comparison operator in a FILTER mask reads the
// corresponding values, with scalar expansion only (ECMA-376 Part 1,
// 18.17.2.2 and 18.17.2.6). The result feeds a single consuming formula.
import { expect, test } from 'bun:test';
import { down, evalA, value } from './order-eval';

const cells = { ...down('A', [10, 20, 30, 40]), ...down('B', [1, 2, 3, 4]) };
test('scalar operands work on either side of a mask and the fallback stays lazy', () => {
  const result = evalA('SUM(FILTER(A1:A4,(B1:B4>1)*(4>B1:B4),C1))', { ...cells, C1: { f: 'X()' } });
  expect(result.value).toBe('50');
  expect(result.events).toEqual([]);
  expect(value('SUM(FILTER(A1:A4,-B1:B4<=-3))', cells)).toBe('70');
  expect(value('SUM(FILTER(A1:A4,B1:B4%>=0.03))', cells)).toBe('70');
  expect(value('SUM(FILTER({1,2,3},{2,3,4}>2))')).toBe('5');
  expect(value('SUM(FILTER(A1:A4,B1:B4>5,18))', cells)).toBe('18');
});

test('two matching arrays preserve their positions, including empty cells', () => {
  expect(value('SUM(FILTER(A1:A4,A1:A4=B1:B4*10))', cells)).toBe('100');
  expect(value('SUM(FILTER(A1:A4,B1:B4=0))', { ...cells, B2: 0 })).toBe('20');
  expect(value('SUM(FILTER(A1:A4,(B1:B4<2)+(B1:B4>3)))', cells)).toBe('50');
  expect(
    value('SUM(FILTER(A1:A4,B1:B4=0))', { ...down('A', [10, 20, 30, 40]), B1: 1, B4: 2 })
  ).toBe('50');
});

test('different shapes cannot broadcast into a product and a large reference stops before its first read', () => {
  expect(value('SUM(FILTER(A1:A4,B1:B4>{1,2,3,4}))', cells)).toBe('outside-subset array-operation');
  expect(value('SUM(FILTER(A1:A4,B1:B4>A1:A3))', cells)).toBe('outside-subset array-operation');
  const result = evalA('SUM(FILTER({1;2},B1:B1048576>0))', cells);
  expect(result.value).toBe('outside-subset array-operation');
  expect(result.reads).toEqual([]);
  expect(result.steps).toBeLessThan(40);
});

test('a cell error or an unknown value cannot turn into a true mask', () => {
  expect(value('SUM(FILTER(A1:A4,B1:B4>0))', { ...cells, B2: { error: '#N/A' } })).toBe(
    'function-not-calculated FILTER'
  );
  const result = evalA('SUM(FILTER(A1:A4,B1:B4>0))', { ...cells, B3: { f: 'X()' } });
  expect(result.events).toEqual(['B3']);
  expect(result.value).toContain('input-not-calculated');
});

test('the work cap includes every mask element', () => {
  const formula = 'SUM(FILTER(A1:A4,(B1:B4+1)>2))';
  const result = evalA(formula, cells);
  expect(result.value).toBe('90');
  expect(evalA(formula, cells, { maxRunSteps: result.steps }).value).toBe('90');
  expect(evalA(formula, cells, { maxRunSteps: result.steps - 1 }).value).toBe('limit');
});
