/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The work bounds of the array order family: each read counts its positions before it allocates,
// each sort counts its comparisons, and the step cap of the run (design D6) stops a call that
// would pass it before the work.
import { describe, expect, test } from 'bun:test';
import type { MemoryCell } from '../../../__tests__/memory-source';
import { evalA } from './order-eval';

/** Column A from row 1 holding `n` numbers in reverse order. */
function reversed(n: number): Record<string, MemoryCell> {
  const cells: Record<string, MemoryCell> = {};
  for (let i = 0; i < n; i += 1) cells[`A${i + 1}`] = n - i;
  return cells;
}

describe('work bounds', () => {
  test('a sort counts its positions and at most n * ceil(log2 n) + n comparisons', () => {
    const n = 512;
    const r = evalA(`INDEX(SORT(A1:A${n}),1,1)`, reversed(n));
    expect(r.value).toBe('1');
    // Reading, validation and output each cost n. Comparison costs at most n * 9.
    expect(r.steps).toBeLessThanOrEqual(2 * n + n * 9 + n + 64);
    // Each of the nine levels compares n / 2 pairs when both halves are reversed.
    expect(r.steps).toBeGreaterThanOrEqual(3 * n + (n / 2) * 9);
  });

  test('a reference past the step cap reads no cell', () => {
    const r = evalA('SUM(SORT(A1:A1000000))', reversed(10));
    expect(r.value).toBe('limit');
    expect(r.reads).toEqual([]);
    const f = evalA('SUM(FILTER(A1:C100000,A1:A100000))', reversed(10), { maxRunSteps: 1_000 });
    expect(f.value).toBe('limit');
    expect(f.reads).toEqual([]);
  });

  test('a cap below the work stops the call; the same cap with room calculates', () => {
    const cells = reversed(64);
    const full = evalA('SUM(SORT(A1:A64))', cells);
    expect(full.value).toBe('2080');
    expect(evalA('SUM(SORT(A1:A64))', cells, { maxRunSteps: full.steps }).value).toBe('2080');
    expect(evalA('SUM(SORT(A1:A64))', cells, { maxRunSteps: full.steps - 1 }).value).toBe('limit');
    const unique = evalA('SUM(UNIQUE(A1:A64))', cells);
    expect(unique.value).toBe('2080');
    expect(evalA('SUM(UNIQUE(A1:A64))', cells, { maxRunSteps: unique.steps - 1 }).value).toBe(
      'limit'
    );
  });

  test('UNIQUE and FILTER work is linear in the positions', () => {
    const small = evalA('SUM(UNIQUE(A1:A100))', reversed(100)).steps;
    const large = evalA('SUM(UNIQUE(A1:A400))', reversed(400)).steps;
    expect(large).toBeLessThanOrEqual(4 * small + 16);
    const cells = {
      ...reversed(400),
      ...Object.fromEntries(Array.from({ length: 400 }, (_, i) => [`B${i + 1}`, i % 2] as const)),
    };
    const filter = evalA('SUM(FILTER(A1:A400,B1:B400))', cells);
    expect(filter.value).toBe(String((200 * 401) / 2 - 100));
    // Each argument: its positions and a read of its existing cells; the include scan; and the
    // new array of 200 rows, which SUM then reads one step each.
    expect(filter.steps).toBeLessThanOrEqual(2 * 400 + 2 * 400 + 400 + 200 + 200 + 16);
  });
});
