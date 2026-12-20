/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { describe, expect, test } from 'bun:test';
import { cellKey, MAX_COLS, MAX_ROWS } from '@xlsx-editor.dev/core/store';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { SheetKeys } from '../sheet-keys';
import { consumeSteps, keySteps, sheetIndexOf, snapshotState, sortedKeys } from '../snapshot';
import { gridBook, open } from './fixtures';

const ignore = () => {};
const last = cellKey(MAX_ROWS - 1, MAX_COLS - 1);

function check(keys: SheetKeys, expected: number[]) {
  expect(keys.length).toBe(expected.length);
  expect([...keys]).toEqual(expected);
  expect(keys.at(keys.length)).toBeUndefined();
  expect(keys.at(-1)).toBeUndefined();
  for (let i = 0; i < expected.length; i++) {
    const key = expected[i]!;
    if (keys.at(i) !== key || keys.lowerBound(key) !== i || keys.lowerBound(key + 1) !== i + 1)
      throw new Error(`Wrong key or rank at position ${i} for key ${key}`);
  }
}

describe('sheet keys', () => {
  test('the empty sheet and both grid limits have exact positions', () => {
    const empty = SheetKeys.empty();
    check(empty, []);
    expect(empty.lowerBound(last)).toBe(0);
    expect(empty.with(0, false, ignore)).toBe(empty);
    const high = empty.with(last, true, ignore);
    const both = high.with(0, true, ignore);
    expect(both.with(0, true, ignore)).toBe(both);
    expect(both.with(last - 1, false, ignore)).toBe(both);
    expect(both.lowerBound(last - 1)).toBe(1);
    check(both.with(last, false, ignore).with(0, false, ignore), []);
    check(both, [0, last]);
    check(high, [last]);
    check(empty, []);
  });

  test('a partial last page keeps its neighbors as the sheet grows and shrinks', () => {
    for (const length of [0, 1, 63, 64, 65, 127, 128, 129, 193, 257, 513, 1025]) {
      const expected = Array.from({ length }, (_, i) => 2 * i);
      const built = consumeSteps(SheetKeys.build(expected));
      const longer = built.with(last, true, ignore);
      check(longer, [...expected, last]);
      check(longer.with(last, false, ignore), expected);
      check(built, expected);
    }
  });

  test('a cancelled split leaves the original and a second revision intact', () => {
    const initial = Array.from({ length: 64 * 8 }, (_, i) => 2 * i);
    const keys = consumeSteps(SheetKeys.build(initial));
    const other = keys.with(0, false, ignore);
    let work = 0;
    const added = keys.with(1, true, () => work++);
    expect(work).toBeGreaterThan(64);
    for (let limit = 0; limit < work; limit++) {
      let visits = 0;
      expect(() =>
        keys.with(1, true, () => {
          if (visits++ === limit) throw new Error('cancelled');
        })
      ).toThrow('cancelled');
    }
    check(added, [0, 1, ...initial.slice(1)]);
    check(other, initial.slice(1));
    check(keys, initial);
  });

  test('ordered and mixed edits agree with a fresh sort across splits, merges and rotations', () => {
    let keys = SheetKeys.empty();
    const seen = new Set<number>();
    let peak = 0;
    const edit = (n: number, present: boolean) => {
      const key = last - n * 257;
      let work = 0;
      const next = keys.with(key, present, () => work++);
      peak = Math.max(peak, work);
      if ((keys === next) !== (seen.has(key) === present)) throw new Error('wrong identity');
      if (present) seen.add(key);
      else seen.delete(key);
      keys = next;
    };
    const compare = () =>
      check(
        keys,
        [...seen].sort((a, b) => a - b)
      );
    for (let i = 0; i < 8192; i++) edit(i, true);
    compare();
    const prior = keys;
    for (let i = 0; i < 8192; i++) edit(i, false);
    check(keys, []);
    for (let i = 8191; i >= 0; i--) edit(i, true);
    compare();
    // A fixed permutation alternates insertions and removals in a bounded key space.
    for (let i = 0; i < 32768; i++) {
      const n = (i * 7919) % 12289;
      edit(n, !seen.has(last - n * 257));
      if (i % 2048 === 0) compare();
    }
    compare();
    check(
      prior,
      Array.from({ length: 8192 }, (_, i) => last - (8191 - i) * 257)
    );
    expect(peak).toBeLessThan(192);
  });

  test('one million sparse keys build once and a thousand gap edits stay bounded', () => {
    const count = 1_000_000;
    function* cells() {
      for (let i = 0; i < count; i++) yield cellKey(i, 1);
    }
    const build = SheetKeys.build(cells());
    let steps = 0;
    let next = build.next();
    while (!next.done) {
      steps++;
      next = build.next();
    }
    // A step for each existing key, each 64-key leaf and each branch.
    expect(steps).toBe(count + 2 * Math.ceil(count / 64) - 1);
    const original = next.value;
    let keys = original;
    let peak = 0;
    for (let i = 0; i < 1000; i++) {
      const r = (i * 7919) % count;
      const gap = cellKey(r, 0);
      let visits = 0;
      const inserted = keys.with(gap, true, () => visits++);
      peak = Math.max(peak, visits);
      expect(inserted.lowerBound(gap)).toBe(r);
      expect(inserted.at(r)).toBe(gap);
      expect(inserted.at(r + 1)).toBe(gap + 1);
      expect(original.at(r)).toBe(gap + 1);
      visits = 0;
      keys = inserted.with(gap, false, () => visits++);
      peak = Math.max(peak, visits);
      expect(keys.at(r)).toBe(gap + 1);
    }
    expect(peak).toBeLessThan(192);
    let i = 0;
    for (const key of keys) {
      if (key !== cellKey(i, 1)) throw new Error(`Wrong sparse key at ${i}`);
      i++;
    }
    expect(i).toBe(count);
  });
});

describe('snapshot key construction', () => {
  test('a paused build shares the finished index and only counts its keys once', () => {
    const { snapshot } = open(gridBook(100));
    const state = snapshotState(snapshot)!;
    const index = sheetIndexOf(state, 0)!;
    const paused = keySteps(state, 0, index);
    for (let i = 0; i < 130; i++) expect(paused.next().done).toBe(false);
    expect(state.keys.has(0)).toBe(false);
    expect(snapshot.work()).toMatchObject({ sheetsIndexed: 0, keysSorted: 0 });
    const ready = sortedKeys(state, 0, index);
    expect(consumeSteps(paused)).toBe(ready);
    expect(sortedKeys(state, 0, index)).toBe(ready);
    expect(snapshot.work()).toMatchObject({ sheetsIndexed: 1, keysSorted: 300 });
  });

  test('an unavailable sheet still lists its positions in row and column order', () => {
    const rows =
      row(1, [c('D1', 4), c('A1', 1), c('B1', 2)]) +
      row(2, [c('B2', 2)]) +
      row(MAX_ROWS, [c('XFD1048576', 8), c('A1048576', 7)]);
    const { snapshot } = open(buildXlsx({ sheets: [{ name: 'S', rows }] }));
    const state = snapshotState(snapshot)!;
    const index = sheetIndexOf(state, 0)!;
    expect(index.problems.some((p) => p.code === 'cell-out-of-order')).toBe(true);
    check(sortedKeys(state, 0, index), [0, 1, 3, MAX_COLS + 1, cellKey(MAX_ROWS - 1, 0), last]);
    expect(snapshot.work()).toMatchObject({ sheetsIndexed: 1, keysSorted: 6 });
  });
});
