/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Criteria ranges of one call that overlap and start on different rows (ECMA-376 Part 1,
// 18.17.7.21, 18.17.7.56 and 18.17.7.308). A later range of the call can add numbers to a shared
// scan that an earlier criterion of the same call already read. `offset-model.ts` gives each
// expected value.
import { expect, test } from 'bun:test';
import type { MemoryCell } from '../../__tests__/memory-source';
import { OVERHANG, answer, numbers, randomCall, randomColumns, textOf } from './offset-model';
import { pass, type Pass } from './pass-eval';

const cellsOf = (columns: Readonly<Record<string, readonly number[]>>) => {
  const cells: Record<string, MemoryCell> = {};
  for (const [col, list] of Object.entries(columns))
    list.forEach((value, i) => void (cells[col + (i + 1)] = value));
  return cells;
};

/** Order comparisons over the first rows of a column, in both directions. They sort its numbers. */
function sort(book: Pass, col: string, rows: number, top: number) {
  for (let i = 1; i <= 8; i += 1)
    book.run(`COUNTIF(${col}1:${col}${rows},"${i % 2 ? '>' : '<='}${Math.floor((i * top) / 9)}")`);
}

const WEEKS = [
  298, 330, 690, 992, 1102, 976, 970, 242, 1332, 342, 1774, 904, 1788, 1022, 8, 432, 720, 1584,
  1226, 1006, 562, 154, 1904, 550, 446, 964,
];

for (const [name, last] of [
  ['between', 964],
  ['below', 2],
  ['above', 3000],
] as const)
  test(`a later range that adds a number ${name} the others keeps the earlier matches`, () => {
    const weeks = [...WEEKS.slice(0, 25), last];
    const cells = { ...cellsOf({ A: weeks }), ...cellsOf({ D: weeks.map((_, i) => i + 1) }) };
    const book = pass(cells);
    for (const bound of [100, 300, 500, 700, 900, 1100])
      expect(book.run(`COUNTIF(A1:A25,">${bound}")`).value).toBe(
        String(weeks.slice(0, 25).filter((n) => n > bound).length)
      );
    const rest = 'A2:A26,">0",A2:A26,"<5000",A2:A26,">=1",A2:A26,"<=4999"';
    // The thirteen weeks with 815 or more, and the other twelve.
    const rows = (test: (n: number) => boolean) =>
      weeks.slice(0, 25).flatMap((n, i) => (test(n) ? [i + 1] : []));
    const high = rows((n) => n >= 815);
    const low = rows((n) => n < 815);
    expect([high.length, low.length]).toEqual([13, 12]);
    const sum = (list: readonly number[]) => String(list.reduce((a, b) => a + b, 0));
    expect(book.run(`COUNTIFS(A1:A25,">=815",${rest})`).value).toBe('13');
    expect(book.run(`COUNTIFS(A1:A25,"<815",${rest})`).value).toBe('12');
    expect(book.run(`SUMIFS(D1:D25,A1:A25,">=815",${rest})`).value).toBe(sum(high));
    expect(book.run(`SUMIFS(D1:D25,A1:A25,"<815",${rest})`).value).toBe(sum(low));
    // The same bound again, and the pairs in the reverse order.
    expect(book.run(`COUNTIFS(${rest},A1:A25,">=815")`).value).toBe('13');
  });

for (const equal of [false, true])
  test(`one to eight pairs from different rows match the model, ${equal ? 'with' : 'without'} equal numbers`, () => {
    const s = numbers(equal ? 11 : 7);
    const sizes = new Map<number, number>();
    let selected = 0;
    for (let round = 0; round < 700; round += 1) {
      const height = 17 + s.below(30);
      const top = s.pick([200, 2000]);
      const columns = randomColumns(s, height + OVERHANG, top, equal);
      const book = pass(cellsOf(columns), s.pick([undefined, undefined, undefined, 400]));
      if (s.next() < 0.85) sort(book, 'A', height, top);
      if (s.next() < 0.3) sort(book, 'B', height, top);
      const calls = Array.from({ length: 4 }, () =>
        randomCall(s, s.pick([1, 2, 3, 4, 5, 6, 7, 8]), height, top)
      );
      // A repeated call takes the kept result, and a longer one continues the earlier one.
      for (const call of [...calls, calls[0]!, { ...calls[1]!, height: height + 1 }]) {
        const text = textOf(call);
        const value = answer(call, columns);
        const expected = value === undefined ? '#DIV/0!' : String(value);
        // A stop at the step cap in the middle of a call leaves the scans correct.
        if (s.next() < 0.2) book.run(text, 1 + s.below(250));
        const shared = book.run(text);
        const alone = book.alone(text);
        expect([round, text, shared.value]).toEqual([round, text, expected]);
        expect([round, text, alone.value]).toEqual([round, text, expected]);
        expect(shared.reads).toEqual(alone.reads);
        sizes.set(call.pairs.length, (sizes.get(call.pairs.length) ?? 0) + 1);
        if (value) selected += 1;
      }
    }
    // The calls cover each size, and many of them select rows.
    for (let n = 1; n <= 8; n += 1) expect(sizes.get(n)).toBeGreaterThan(300);
    expect(selected).toBeGreaterThan(2000);
  }, 60_000);
