/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { expect, test } from 'bun:test';
import { MAX_COLS, MAX_ROWS } from '@xlsx-editor.dev/core/store';
import type { CellArea, CellRef } from '../../formula-engine/source';
import { FormulaPoints } from '../formula-points';

const whole = { top: 0, bottom: MAX_ROWS - 1, left: 0, right: MAX_COLS - 1 };
const step = () => {};
const ascending = (a: number, b: number) => a - b;

function query(points: FormulaPoints, sheet: string, area: CellArea) {
  let work = 0;
  const ids: number[] = [];
  points.visit(
    sheet,
    area,
    () => {
      work += 1;
    },
    (id) => ids.push(id)
  );
  return { ids: ids.sort(ascending), work };
}

test('include both edges, preserve high key bits and replace or remove exactly one address', () => {
  const points = new FormulaPoints();
  const sheet = '__proto__';
  const first = { sheet, row: 0, col: 0 };
  const high = { sheet, row: 2 ** 18, col: 0 };
  const last = { sheet, row: whole.bottom, col: whole.right };
  const other = { ...high, sheet: 'constructor' };
  points.set(first, 0, step);
  points.set(last, 7, step);
  points.set(high, 3, step);
  points.set(other, 11, step);
  expect(points.get(first)).toBe(0);
  expect(points.get(high)).toBe(3);
  expect(query(points, sheet, whole).ids).toEqual([0, 3, 7]);
  expect(query(points, sheet, { ...whole, right: 0 }).ids).toEqual([0, 3]);
  expect(query(points, sheet, { ...whole, top: high.row }).ids).toEqual([3, 7]);

  points.set({ ...high }, 44, step);
  points.delete(first, step);
  points.delete(first, step);
  expect(points.get(first)).toBeUndefined();
  expect(points.get(high)).toBe(44);
  expect(query(points, sheet, { ...whole, right: 0 }).ids).toEqual([44]);
  expect(query(points, sheet, whole).ids).toEqual([7, 44]);
  points.delete(last, step);
  points.delete(high, step);
  expect(query(points, sheet, whole)).toEqual({ ids: [], work: 1 });
  expect(query(points, other.sheet, whole).ids).toEqual([11]);
  points.set(last, 0, step);
  expect(query(points, sheet, { ...whole, left: last.col }).ids).toEqual([0]);
});

test('compare the exact IDs after each edit with an independent scan', () => {
  const points = new FormulaPoints();
  let seed = 0x5eed;
  const random = (bound: number) => {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
    return Math.floor((seed / 2 ** 32) * bound);
  };
  // Each object has a distinct position. Mix a populated row, a column and sparse cells.
  const places = Array.from({ length: 256 }, (_, i): CellRef => ({
    sheet: i % 2 === 0 ? 'A' : 'B',
    row: i < 64 ? 0 : i * 4096 + random(4096),
    col: i < 64 ? i : i < 128 ? 63 : random(MAX_COLS),
  }));
  const current = new Map<CellRef, number>();
  for (let id = 0; id < 1024; id += 1) {
    const ref = places[random(places.length)]!;
    if (random(3) === 0) {
      points.delete({ ...ref }, step);
      current.delete(ref);
    } else {
      points.set({ ...ref }, id, step);
      current.set(ref, id);
    }
    expect(points.get(ref)).toBe(current.get(ref));
    const a = places[random(places.length)]!;
    const b = places[random(places.length)]!;
    const area = {
      top: Math.min(a.row, b.row),
      bottom: Math.max(a.row, b.row),
      left: Math.min(a.col, b.col),
      right: Math.max(a.col, b.col),
    };
    const expected: number[] = [];
    for (const [at, value] of current) {
      if (at.sheet !== a.sheet || at.row < area.top || at.row > area.bottom) continue;
      if (at.col >= area.left && at.col <= area.right) expected.push(value);
    }
    expect(query(points, a.sheet, area).ids).toEqual(expected.sort(ascending));
  }
});

test('skip unrelated rows and columns for a point, a whole band and a rectangle', () => {
  const points = new FormulaPoints();
  const sheet = 'Sparse';
  const at = (i: number) => ({ sheet, row: 128 * i + 2, col: 4 * i + 1 });
  let work = 0;
  const count = () => {
    work += 1;
  };
  for (let i = 0; i < 4096; i += 1) points.set(at(i), i, count);
  const { row, col } = at(2047);
  const band = { ...whole, left: col, right: col };
  expect(query(points, sheet, { ...band, top: row, bottom: row })).toEqual({
    ids: [2047],
    work: 1,
  });
  expect(work).toBeLessThan(4096 * 60);
  for (const area of [band, { ...whole, top: row, bottom: row }]) {
    const result = query(points, sheet, area);
    expect(result.ids).toEqual([2047]);
    expect(result.work).toBeLessThan(40);
  }
  const rectangle = query(points, sheet, {
    ...whole,
    left: at(128).col,
    right: at(640).col,
    top: at(640).row,
  });
  expect(rectangle.ids).toEqual([640]);
  expect(rectangle.work).toBeLessThan(160);

  const gap = { sheet, row, col: col + 1 };
  const empty = { ...whole, left: gap.col, right: gap.col };
  expect(query(points, sheet, empty)).toEqual({ ids: [], work: 5 });
  work = 0;
  points.set(gap, 4096, count);
  expect(query(points, sheet, empty).ids).toEqual([4096]);
  points.delete(gap, count);
  expect(query(points, sheet, empty)).toEqual({ ids: [], work: 5 });
  expect(work).toBeLessThan(100);
});

test('charge every result before delivery and stop on the first refused step', () => {
  const points = new FormulaPoints();
  points.set({ sheet: 'S', row: 0, col: 0 }, 0, step);
  points.set({ sheet: 'S', row: 1, col: 0 }, 1, step);
  const full = query(points, 'S', whole);
  expect(full).toEqual({ ids: [0, 1], work: 4 });
  const seen: number[] = [];
  let work = 0;
  const limit = () => {
    work += 1;
    if (work === full.work) throw new Error('visit limit');
  };
  expect(() => points.visit('S', whole, limit, (id) => seen.push(id))).toThrow('visit limit');
  expect(seen).toHaveLength(1);
  expect(work).toBe(full.work);
});

test('split at every bit of a cell key and collapse the deepest path', () => {
  const points = new FormulaPoints();
  const sheet = 'Bits';
  const origin = { sheet, row: 0, col: 0 };
  points.set(origin, 0, step);
  for (let bit = 0; bit < 34; bit += 1) {
    const key = 2 ** bit;
    points.set({ sheet, row: Math.floor(key / MAX_COLS), col: key % MAX_COLS }, bit + 1, step);
  }
  const firstRow = { ...whole, bottom: 0 };
  const expected = Array.from({ length: 14 }, (_, i) => i + 1);
  expect(query(points, sheet, firstRow).ids).toEqual([0, ...expected]);
  points.delete(origin, step);
  expect(query(points, sheet, firstRow).ids).toEqual(expected);
  expect(query(points, sheet, { ...whole, right: 0 }).ids).toEqual(
    Array.from({ length: 20 }, (_, i) => i + 15)
  );
});

test('propagate a refusal during insertion and deletion', () => {
  const first = { sheet: 'S', row: 0, col: 1 };
  const next = { ...first, row: 1 };
  for (const insert of [true, false]) {
    const points = new FormulaPoints();
    points.set(first, 0, step);
    if (!insert) points.set(next, 1, step);
    let work = 0;
    const limit = () => {
      work += 1;
      if (work === 3) throw new Error('update limit');
    };
    expect(() => {
      if (insert) points.set(next, 1, limit);
      else points.delete(next, limit);
    }).toThrow('update limit');
    expect(work).toBe(3);
  }
});

test('split a single column at every width and join its rows again', () => {
  const points = new FormulaPoints();
  const sheet = 'Costs';
  let work = 0;
  for (let row = 0; row < 1024; row++) {
    points.set({ sheet, row, col: 0 }, row, () => work++);
  }
  // One row path per insertion and a bounded number of column groups.
  expect(work).toBeLessThan(1024 * 18);
  for (const col of [1, 4, 64, 1024]) {
    const extra = { sheet, row: 11, col };
    points.set(extra, 1024, step);
    const a = { ...whole, top: 10, bottom: 12, right: col - 1 };
    const b = { ...a, right: col };
    expect(query(points, sheet, a).ids).toEqual([10, 11, 12]);
    expect(query(points, sheet, b).ids).toEqual([10, 11, 12, 1024]);
    points.delete({ sheet, row: 11, col: 0 }, step);
    expect(query(points, sheet, a).ids).toEqual([10, 12]);
    expect(query(points, sheet, b).ids).toEqual([10, 12, 1024]);
    points.delete(extra, step);
    points.set({ sheet, row: 11, col: 0 }, 11, step);
    expect(query(points, sheet, b).ids).toEqual([10, 11, 12]);
    expect(query(points, sheet, { ...b, left: col }).ids).toEqual([]);
  }
});
