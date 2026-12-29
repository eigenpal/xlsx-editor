/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The LOOKUP calls (ECMA-376 Part 1, 18.17.7.202) of one pass share the keys that they read. Each
// call must give the result and the inputs of a call that reads the keys alone.
import { expect, test } from 'bun:test';
import { formatCellRef } from '@xlsx-editor.dev/core/store';
import { SharedRanges } from '../../../criteria/shared-ranges';
import type { MemoryCell } from '../../../__tests__/memory-source';
import { evalRef } from './reference-eval';

type Cells = Record<string, MemoryCell>;
/** Keys from row 1 of column A and results in B, and the same lines in rows 101 and 102. */
function lines(keys: readonly (MemoryCell | undefined)[]): Cells {
  const cells: Cells = {};
  keys.forEach((key, i) => {
    if (key !== undefined) {
      cells['A' + (i + 1)] = key;
      cells[formatCellRef({ row: 100, col: i })] = key;
    }
    cells['B' + (i + 1)] = i * 10;
    cells[formatCellRef({ row: 101, col: i })] = i * 10;
  });
  return cells;
}

/** Run each formula alone and then in one pass. Return the store of the pass. */
function compare(cells: Cells, formulas: readonly string[]) {
  const shared = new SharedRanges();
  let steps = 0;
  for (const text of formulas) {
    const alone = evalRef(text, cells);
    const together = evalRef(text, cells, { shared });
    steps += together.steps;
    expect([text, together.value, together.reads]).toEqual([text, alone.value, alone.reads]);
  }
  return { shared, steps };
}
const calls = (count: number, lookups: readonly string[]) => {
  const end = formatCellRef({ row: 100, col: count - 1 }).replace(/\d+/, '');
  return lookups.flatMap((v) => [
    `LOOKUP(${v},A1:A${count},B1:B${count})`,
    `LOOKUP(${v},A1:B${count})`,
    `LOOKUP(${v},A101:${end}101,A102:${end}102)`,
    `LOOKUP(${v},A2:A${count},B2:B${count})`,
  ]);
};

test('numbers, texts and empty cells give the results and the inputs of a single call', () => {
  const lookups = [
    '0',
    '1',
    '3',
    '3.5',
    '9',
    '99',
    '-1',
    '"b"',
    '"B"',
    '"bb"',
    '""',
    '"é"',
    'TRUE',
    'Z9',
    '1/0',
  ];
  for (const keys of [
    [1, 3, 5, 7, 9],
    [undefined, undefined, 2, 3, 4, undefined],
    ['a', 'B', 'bb', 'c d'],
    [undefined, 'a', 'b'],
    // These lines stop a call. Their keys must not be kept.
    [1, 3, 2, 7],
    [1, 'a', 3],
    [1, 2, undefined, 4],
    [1, 2, true],
    ['a', 'é'],
    [1, 2, { error: '#N/A' }],
    [undefined, undefined],
  ] as const) {
    const { shared } = compare(lines(keys), calls(keys.length, [...lookups, ...lookups]));
    const valid = compare(lines(keys), calls(keys.length, ['2', '"b"', '2', '"b"'])).shared;
    expect(shared.work.reused).toBeGreaterThanOrEqual(valid.work.reused);
  }
});

test('two orders of a calculated decimal stop a call that uses kept keys', () => {
  // 0.1+0.2 is 0.30000000000000004, which is 0.3 at 15 digits.
  const cells = lines([0.1, 0.1 + 0.2, 0.5]);
  const { shared } = compare(cells, calls(3, ['0.4', '0.3', '0.5', '0.1+0.2', '0.2', '0.3']));
  expect(shared.work.reused).toBeGreaterThan(10);
  // Two such keys side by side are never kept.
  const whole = calls(2, ['0.4', '0.4', '0.3']).filter((text) => !text.includes('A2:'));
  const near = compare(lines([0.3, 0.1 + 0.2]), whole).shared;
  expect(near.work.reused).toBe(0);
});

test('400 calls read 500 keys once, and a store at its limit starts again', () => {
  const cells = lines(Array.from({ length: 500 }, (_, i) => i * 2));
  const formulas = Array.from(
    { length: 400 },
    (_, i) => `LOOKUP(${i * 2 + (i % 3)},A1:A500,B1:B500)`
  );
  const { shared, steps } = compare(cells, formulas);
  expect(shared.work.reused).toBe(399);
  expect(steps).toBeLessThan(400 * 25);
  const small = new SharedRanges(100);
  for (const text of formulas.slice(0, 20))
    expect(evalRef(text, cells, { shared: small }).value).toBe(evalRef(text, cells).value);
  expect(small.work.restarts).toBe(19);
});

test('an empty lookup value over number keys that are known reads no key again', () => {
  const cells = lines(Array.from({ length: 500 }, (_, i) => i * 2));
  const empty = (count: number) =>
    Array.from({ length: count }, (_, i) => `LOOKUP(Z${i + 1},A1:A500,B1:B500)`);
  const { steps } = compare(cells, ['LOOKUP(4,A1:A500,B1:B500)', ...empty(400)]);
  expect(steps).toBeLessThan(1500 + 400 * 10);
  // The first call can also be the one with no lookup value.
  expect(compare(cells, empty(400)).steps).toBeLessThan(1500 + 400 * 10);
  expect(evalRef('LOOKUP(Z1,A1:A500,B1:B500)', cells).value).toBe('#N/A');
});
