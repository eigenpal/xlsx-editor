/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { describe, expect, test } from 'bun:test';
import type { CellArea } from '../../formula-engine/source';
import { GraphBudget, GraphStopped } from '../budget';
import { ReverseEdges } from '../reverse-edges';

describe('sparse reader identities', () => {
  test('a point can gain, lose and regain several readers', () => {
    const index = new ReverseEdges();
    const ref = { sheet: 'S', row: 0, col: 1 };
    const area = { top: 0, bottom: 0, left: 1, right: 1 };
    const { step } = new GraphBudget();
    const ids = () => {
      const got: number[] = [];
      index.visit(ref, step, (id) => got.push(id));
      return got;
    };
    for (const id of [0, 0, 1, 2, 1]) index.change('S', area, id, true, step);
    expect(ids()).toEqual([0, 1, 2]);
    for (const id of [1, 2, 0]) index.change('S', area, id, false, step);
    expect(ids()).toEqual([]);
    index.change('S', area, 7, true, step);
    expect(ids()).toEqual([7]);
  });

  test('intersections match a scan after additions, duplicate inputs and removals', () => {
    let state = 27;
    const unsigned = (n: number) => {
      state = (Math.imul(1664525, state) + 1013904223) >>> 0;
      return (state >>> 8) % n;
    };
    const index = new ReverseEdges();
    const { step } = new GraphBudget();
    const active = new Map<number, { sheet: string; area: CellArea }>();
    for (let i = 0; i < 5000; i++) {
      const id = unsigned(350);
      const old = active.get(id);
      if (old) {
        index.change(old.sheet, old.area, id, false, step);
        active.delete(id);
      }
      if (!old || unsigned(2) === 1) {
        const top = unsigned(100),
          left = unsigned(64);
        const area = { top, left, bottom: top + unsigned(36), right: left + unsigned(8) };
        const sheet = String(unsigned(2));
        active.set(id, { sheet, area });
        index.change(sheet, area, id, true, step);
        if (i % 7 === 0) index.change(sheet, area, id, true, step);
      }
      const sheet = String(unsigned(2)),
        row = unsigned(136),
        col = unsigned(72);
      const answer: number[] = [];
      for (const [key, r] of active) {
        const a = r.area;
        if (r.sheet === sheet && row >= a.top && row <= a.bottom && col >= a.left && col <= a.right)
          answer.push(key);
      }
      const actual: number[] = [];
      index.visit({ sheet, row, col }, step, (n) => actual.push(n));
      expect(actual.sort((a, b) => a - b)).toEqual(answer.sort((a, b) => a - b));
    }
  });

  test('ordered full columns stay bounded and sparse, even after deleting every other column', () => {
    const index = new ReverseEdges();
    const budget = new GraphBudget();
    const column = (i: number) => ({ top: 0, bottom: 1048575, left: i, right: i });
    for (let i = 0; i < 16384; i++) index.change('S', column(i), i, true, budget.step);
    for (let i = 1; i < 16384; i += 2) index.change('S', column(i), i, false, budget.step);
    for (const col of [0, 1, 2, 33, 1024, 11875, 16382, 16383]) {
      const got: number[] = [];
      const query = new GraphBudget({ visits: 48 });
      index.visit({ sheet: 'S', row: 1048575, col }, query.step, (n) => got.push(n));
      expect(got).toEqual(col % 2 === 0 ? [col] : []);
    }
  });

  test('the budget covers misses, insertion work and cancellation', () => {
    const index = new ReverseEdges();
    const one = new GraphBudget({ visits: 1 });
    index.visit({ sheet: 'S', row: 0, col: 0 }, one.step, () => {
      throw Error();
    });
    expect(() =>
      index.change('S', { top: 0, bottom: 9, left: 0, right: 0 }, 1, true, one.step)
    ).toThrow('visits');
    expect(() => new GraphBudget({ visits: NaN })).toThrow(GraphStopped);
    const controller = new AbortController();
    controller.abort();
    const stopped = new GraphBudget({}, controller.signal);
    expect(() => stopped.check()).toThrow('cancelled');
  });
});

test('removing a range moves all readers of its successor exactly once', () => {
  const index = new ReverseEdges();
  const area = (top: number) => ({ top, bottom: top + 1, left: 0, right: 2 });
  const { step } = new GraphBudget();
  const readers = (row: number) => {
    const ids: number[] = [];
    index.visit({ sheet: 'Rates', row, col: 2 }, step, (id) => ids.push(id));
    return ids.sort((a, b) => a - b);
  };
  for (const row of [5, 2, 8, 7, 9]) index.change('Rates', area(row), row, true, step);
  for (const id of [0, 7, 10, 10]) index.change('Rates', area(7), id, true, step);
  index.change('Rates', area(5), 5, false, step);
  expect(readers(5)).toEqual([]);
  expect(readers(7)).toEqual([0, 7, 10]);
  expect(readers(8)).toEqual([0, 7, 8, 10]);
  for (const id of [7, 7, 10]) index.change('Rates', area(7), id, false, step);
  expect(readers(7)).toEqual([0]);
  index.change('Rates', area(7), 0, false, step);
  expect(readers(8)).toEqual([8]);
  expect(readers(3)).toEqual([2]);
});

test('charge every formula reading the same rectangle and stop before the next one', () => {
  const index = new ReverseEdges();
  const a = { top: 0, bottom: 500_000, left: 3, right: 4 };
  const budget = new GraphBudget();
  for (let i = 0; i < 512; i++) index.change('Costs', a, i, true, budget.step);
  expect(budget.visits).toBeLessThan(512 * 4);
  const seen = new Set<number>();
  const short = new GraphBudget({ visits: 20 });
  expect(() =>
    index.visit({ sheet: 'Costs', row: 100, col: 3 }, short.step, (id) => seen.add(id))
  ).toThrow('visits');
  expect(seen.size).toBeGreaterThan(0);
  expect(seen.size).toBeLessThan(20);
});
