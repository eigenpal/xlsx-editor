// The test of many ranges against many single cells (`cellsInBox`): the answer equals a scan of
// every cell, and the counted reads grow with the logarithm of the cells, never with their number.

import { describe, expect, test } from 'bun:test';
import { cellsInBox } from '../store/cells-in-box.ts';

/** A fixed sequence of integers below `n` (a linear congruential generator). */
const sequence = (seed: number) => (n: number) => (seed = (seed * 48271) % 2147483647) % n;

describe('cellsInBox', () => {
  test('equals a scan of every cell', () => {
    const next = sequence(11);
    for (const count of [0, 1, 2, 3, 7, 8, 9, 64, 100]) {
      const cells = Array.from({ length: count }, () => ({ row: next(40), col: next(12) }));
      const holds = cellsInBox(cells);
      for (let i = 0; i < 400; i += 1) {
        const [top, left] = [next(42), next(14)];
        const box = [top, left, top + next(12), left + next(4)] as const;
        const scan = cells.some(
          ({ row, col }) => row >= box[0] && row <= box[2] && col >= box[1] && col <= box[3]
        );
        expect([count, box, holds(box)]).toEqual([count, box, scan]);
      }
    }
  });

  test('a range of all rows reads a few blocks, whatever the number of cells', () => {
    for (const count of [1000, 16_000]) {
      const work = { blocksRead: 0 };
      const holds = cellsInBox(
        Array.from({ length: count }, (_, row) => ({ row, col: 0 })),
        work
      );
      for (let i = 0; i < 1000; i += 1) expect(holds([i, 1, count - 1 - i, 5])).toBe(false);
      expect(work.blocksRead).toBeLessThanOrEqual(1000 * 2 * Math.ceil(Math.log2(count)));
    }
  });
});
