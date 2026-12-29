/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The work and the numeric helpers of the extra ranks family: each call counts its work before
// it does it, a sparse reference costs its cells and not its size, a step cap stops a run at the
// exact step, and the helpers keep their results at their stated digits.
import { describe, expect, test } from 'bun:test';
import type { MemoryCell } from '../../../__tests__/memory-source';
import { RunCounter, resolveEngineLimits } from '../../../engine-limits';
import type { FunctionContext } from '../../../functions/table';
import { percentRank, truncatedRatio } from '../../order-statistics/percent-rank';
import { POSITION_FUNCTIONS } from '../../order-statistics/positions';
import { sortCost } from '../../order-statistics/values';
import { exclusiveAt } from '../exclusive';
import { entries } from '../index';
import { MODE_MULT, modes } from '../mode-mult';
import { GRID, run } from './ranks-eval';

/** A column A of `n` numbers from `at`, each `step` apart. */
function column(n: number, at = 1, step = 1): Record<string, MemoryCell> {
  const cells: Record<string, MemoryCell> = {};
  for (let i = 0; i < n; i++) cells[`A${i + 1}`] = at + i * step;
  return cells;
}

const BASE = new Map([...entries(), ...POSITION_FUNCTIONS]);

/** MODE.MULT called directly in an argument that takes several values, with its exact steps. */
function modeMultCall(numbers: readonly number[]) {
  const counter = new RunCounter(resolveEngineLimits({}));
  const context = { counter, kind: 'many', values: () => undefined } as unknown as FunctionContext;
  const call = MODE_MULT.start(numbers.length, context);
  for (let index = call.next(); index !== undefined; index = call.next())
    call.take(index, { kind: 'number', value: numbers[index]! });
  return { result: call.value(), steps: counter.steps };
}

describe('numeric helpers', () => {
  test('truncatedRatio truncates the exact ratio toward zero', () => {
    expect(truncatedRatio(2n, 3n, 3)).toBe(0.666);
    expect(truncatedRatio(1n, 15n, 3)).toBe(0.066);
    expect(truncatedRatio(57n, 100n, 2)).toBe(0.57);
    expect(truncatedRatio(3n, 10n, 3)).toBe(0.3);
    expect(truncatedRatio(4n, 10_000n, 3)).toBe(0);
    expect(truncatedRatio(49n, 100_000n, 4)).toBe(0.0004);
    expect(truncatedRatio(0n, 5n, 3)).toBe(0);
    // The digit at the last place is truncated too.
    expect(truncatedRatio(2n, 3n, 15)).toBe(0.666666666666666);
    expect(truncatedRatio(1n, 15n, 15)).toBe(0.066666666666666);
  });

  test('truncatedRatio keeps 1, and no ratio below 1 reaches it', () => {
    for (let places = 1; places <= 15; places++) {
      expect(truncatedRatio(7n, 7n, places)).toBe(1);
      expect(truncatedRatio(10n ** 40n - 1n, 10n ** 40n, places)).toBeLessThan(1);
    }
  });

  test('percentRank counts 2n steps for each kind of x, whatever the operands are', () => {
    const steps = (values: readonly number[], x: number, exclusive: boolean) => {
      const counter = new RunCounter(resolveEngineLimits({}));
      percentRank(values, x, 15, exclusive, counter);
      return counter.steps;
    };
    for (const exclusive of [false, true]) {
      expect(steps([0, 1, 2], 1, exclusive)).toBe(6);
      expect(steps([0, 1, 2], 0.3, exclusive)).toBe(6);
      expect(steps([0, 1, 2], 5, exclusive)).toBe(6);
      expect(steps([-Number.MAX_VALUE, Number.MIN_VALUE, 2], 1.1, exclusive)).toBe(6);
      expect(steps([-Number.MAX_VALUE, Number.MAX_VALUE, 0], 5e-324, exclusive)).toBe(6);
    }
  });

  test('exclusiveAt places (n + 1) * p and snaps it to 15 digits', () => {
    const sorted = Float64Array.from([1, 3, 5, 7, 9]);
    expect(exclusiveAt(sorted, 0.5)).toEqual({ kind: 'number', value: 5 });
    expect(exclusiveAt(sorted, 1 / 6)).toEqual({ kind: 'number', value: 1 });
    expect(exclusiveAt(sorted, 5 / 6)).toEqual({ kind: 'number', value: 9 });
    expect(exclusiveAt(sorted, 0.1)).toEqual({ kind: 'error', code: '#NUM!' });
    expect(exclusiveAt(sorted, 0.95)).toEqual({ kind: 'error', code: '#NUM!' });
    expect(exclusiveAt(Float64Array.from([4]), 0.5)).toEqual({ kind: 'number', value: 4 });
  });

  test('modes keeps the order of first occurrence and needs a count of two', () => {
    expect(modes([3, 1, 3, 1, 2])).toEqual([3, 1]);
    expect(modes([2, 9, 9, 2, 9])).toEqual([9]);
    expect(modes([1, 2, 3])).toEqual([]);
    expect(modes([-0, 0])).toEqual([-0]);
    expect(modes([])).toEqual([]);
  });
});

describe('work', () => {
  test('the exclusive and the inclusive forms count the same work', () => {
    for (const [a, b] of [
      ['PERCENTILE.EXC(A1:A5,0.5)', 'PERCENTILE(A1:A5,0.5)'],
      ['PERCENTRANK.EXC(A1:A5,3)', 'PERCENTRANK.INC(A1:A5,3)'],
      ['PERCENTRANK.INC(A1:A5,3)', 'PERCENTRANK(A1:A5,3)'],
      ['RANK.AVG(5,P1:P6,1)', 'RANK.EQ(5,P1:P6,1)'],
    ] as const) {
      expect(run(a, { functions: BASE }).steps).toBe(run(b, { functions: BASE }).steps);
    }
  });

  test('the sort of the exclusive positions counts n * ceil(log2 n) comparisons', () => {
    const at = (n: number) => run('PERCENTILE.EXC(A:A,0.5)', { cells: column(n) }).steps;
    const rank = (n: number) => run('PERCENTRANK.EXC(A:A,1)', { cells: column(n) }).steps;
    // PERCENTRANK.EXC reads the same set and counts 2n in place of the sort.
    for (const n of [5, 64, 300]) expect(at(n) - rank(n)).toBe(sortCost(n) - 2 * n);
  });

  test('a sparse full column costs its cells, not its size', () => {
    for (const [full, small] of [
      ['PERCENTILE.EXC(A:A,0.5)', 'PERCENTILE.EXC(A1:A5,0.5)'],
      ['QUARTILE.EXC(A1:A1048576,1)', 'QUARTILE.EXC(A1:A5,1)'],
      ['PERCENTRANK.EXC(A:A,3)', 'PERCENTRANK.EXC(A1:A5,3)'],
      ['RANK.AVG(3,A:A)', 'RANK.AVG(3,A1:A5)'],
      ['SUM(MODE.MULT(A:A,1))', 'SUM(MODE.MULT(A1:A5,1))'],
    ] as const) {
      expect(run(full)).toEqual(run(small));
    }
  });

  test('MODE.MULT counts each number three times and each result item once', () => {
    // n adds, the count updates and the second pass (2n), and k items: 3n + k.
    expect(modeMultCall([2, 1, 2, 1])).toEqual({
      result: {
        kind: 'array',
        rows: 2,
        cols: 1,
        items: [
          { kind: 'number', value: 2 },
          { kind: 'number', value: 1 },
        ],
      },
      steps: 3 * 4 + 2,
    });
    expect(modeMultCall([1, 1, 2, 3]).steps).toBe(3 * 4 + 1);
    expect(modeMultCall([1, 2, 3]).result).toEqual({ kind: 'error', code: '#N/A' });
    expect(modeMultCall([1, 2, 3]).steps).toBe(3 * 3);
  });

  test('MODE.MULT grows by a fixed amount for each number and each result item', () => {
    const equal = (n: number) => {
      const cells: Record<string, MemoryCell> = {};
      for (let i = 1; i <= n; i++) cells[`A${i}`] = 7;
      return run(`SUM(MODE.MULT(A1:A${n}))`, { cells });
    };
    expect(equal(400).value).toBe('7');
    const d1 = equal(400).steps - equal(200).steps;
    const d2 = equal(800).steps - equal(400).steps;
    expect(d2).toBe(2 * d1);
    // Each pair of values in the result adds the same work: the result items count.
    const pairs = (k: number) => {
      const cells: Record<string, MemoryCell> = {};
      for (let i = 0; i < 2 * k; i++) cells[`A${i + 1}`] = Math.floor(i / 2);
      return run(`COUNT(MODE.MULT(A1:A${2 * k}))`, { cells });
    };
    expect(pairs(50).value).toBe('50');
    expect(pairs(100).steps - pairs(50).steps).toBe(pairs(150).steps - pairs(100).steps);
  });

  test('a run at its step cap calculates, and one step less is a limit', () => {
    for (const formula of [
      'PERCENTILE.EXC(A1:A5,0.8)',
      'QUARTILE.EXC(B1:B8,3)',
      'PERCENTRANK.INC(C1:C6,4)',
      'PERCENTRANK.EXC(C1:C6,4,5)',
      'RANK.AVG(L1,K1:O1,1)',
      'SUM(MODE.MULT(Q1:Q6))',
      'MODE.SNGL(9,1,5,1,9,5,6,6)',
      'PERCENTILE.INC({1,3,2,4},0.3)',
      'QUARTILE.INC(B1:B8,1)',
      'RANK.EQ(L1,K1:O1,1)',
    ]) {
      const { steps, value } = run(formula);
      expect(value).not.toBe('limit');
      expect(run(formula, { limits: { maxRunSteps: steps } }).value).toBe(value);
      expect(run(formula, { limits: { maxRunSteps: steps - 1 } }).value).toBe('limit');
    }
  });

  test('a large set stops at the cap before its sort or its passes', () => {
    const cells = column(5000, 0.5, 0.25);
    for (const formula of [
      'PERCENTILE.EXC(A:A,0.5)',
      'PERCENTRANK.EXC(A:A,10)',
      'RANK.AVG(10,A:A)',
      'SUM(MODE.MULT(A:A))',
    ]) {
      const full = run(formula, { cells });
      expect(full.value).not.toBe('limit');
      expect(run(formula, { cells, limits: { maxRunSteps: 2000 } }).value).toBe('limit');
    }
  });

  test('a stop or a refusal ends the call before the work on the numbers', () => {
    const work = run('PERCENTILE.EXC(A1:A5,0.5)').steps;
    expect(run('PERCENTILE.EXC(A1:A5,0)').steps).toBeLessThan(work);
    // A quart outside 1 to 3 stops at its argument, before the sort.
    const quarter = run('QUARTILE.EXC(B1:B8,3)').steps;
    expect(run('QUARTILE.EXC(B1:B8,4)').steps).toBeLessThan(quarter);
    expect(run('QUARTILE.EXC(B1:B8,0)').steps).toBeLessThan(quarter);
    expect(run('PERCENTRANK.INC(A1:A5,3,0)').steps).toBeLessThan(
      run('PERCENTRANK.INC(A1:A5,3)').steps
    );
    expect(run('MODE.MULT(A1:A5)').steps).toBe(1);
    expect(run('SUM(MODE.MULT(Z5,A1:A5))').steps).toBeLessThan(
      run('SUM(MODE.MULT(A1:A5,Z5))').steps
    );
    expect(run('PERCENTILE.EXC(A1:A5,0.5)', { cells: GRID })).toEqual(
      run('PERCENTILE.EXC(A1:A5,0.5)')
    );
  });
});
