/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The work, the inputs, and the life of the scans that conditional calls share (ECMA-376 Part 1,
// 18.17.7.20, 18.17.7.21, 18.17.7.55, 18.17.7.56, 18.17.7.307 and 18.17.7.308). Each expected
// value is counted by hand from the stated cells. The step counts have no clock.
import { describe, expect, test } from 'bun:test';
import type { MemoryCell } from '../../__tests__/memory-source';
import { unsupported } from '../../../formula/formula-values';
import { MAX_SHARED_UNITS } from '../shared-ranges';
import { cellKey, pass } from './pass-eval';

const REGIONS = ['North', 'South', 'East', 'West'];

/** Rows of a region in A, an amount in B, and a day in C. */
function sales(rows: number): Record<string, MemoryCell> {
  const cells: Record<string, MemoryCell> = {};
  for (let row = 1; row <= rows; row += 1) {
    cells['A' + row] = REGIONS[row % 4]!;
    cells['B' + row] = row;
    cells['C' + row] = 1000 + ((row * 7) % 100);
  }
  return cells;
}

describe('repeated ranges', () => {
  test('later formulas over one range read none of its cells again', () => {
    const book = pass(sales(400));
    const first = book.run('SUMIF(A1:A400,"North",B1:B400)');
    // Rows 4, 8, ..., 400.
    expect(first.value).toBe('20200');
    expect(book.shared.work.cells).toBe(800);
    const later = REGIONS.slice(1).map((r) => book.run(`SUMIF(A1:A400,"${r}",B1:B400)`));
    // Rows 1, 5, ..., then rows 2, 6, ..., then rows 3, 7, ...
    expect(later.map((x) => x.value)).toEqual(['19900', '20000', '20100']);
    expect(book.shared.work.cells).toBe(800);
    // Each one visits its 100 rows and a fixed number of lookups.
    for (const x of later) expect(x.steps).toBeLessThan(140);
    expect(book.alone('SUMIF(A1:A400,"South",B1:B400)').steps).toBeGreaterThan(1200);
  });

  test('the same call takes the kept result', () => {
    const book = pass(sales(400));
    const text = 'SUMIFS(B1:B400,A1:A400,"North",C1:C400,">=1050")';
    const first = book.run(text);
    const again = book.run(text);
    expect(again.value).toBe(first.value);
    expect(again.reads).toEqual(first.reads);
    expect(again.steps).toBeLessThan(25);
    expect(book.shared.work.reused).toBe(1);
  });

  test('a call keeps its function, its target start, and its rules apart from another', () => {
    const book = pass({ A1: 1, A2: 1, A3: 1, A4: 2, B1: 10, B2: 20, B3: 40, B4: 80, B5: 160 });
    expect(book.run('SUMIF(A1:A4,1,B1:B4)').value).toBe('70');
    expect(book.run('SUMIF(A1:A4,1,B2:B5)').value).toBe('140');
    expect(book.run('AVERAGEIF(A1:A4,1,B2:B5)').value).toBe(String(140 / 3));
    expect(book.run('SUMIF(A1:A3,1,B1:B3)').value).toBe('70');
    expect(book.run('SUMIF(A2:A4,1,B1:B3)').value).toBe('30');
    // An empty cell is 0 for COUNTIFS only (18.17.7.56).
    expect(book.run('COUNTIFS(A1:A6,0)').value).toBe('2');
    expect(book.run('COUNTIF(A1:A6,0)').value).toBe('function-not-calculated COUNTIF');
  });

  test('two bounds on one range visit the days between them', () => {
    const book = pass(sales(2000));
    const month = (i: number) =>
      `SUMIFS(B1:B2000,C1:C2000,">=${1000 + i * 10}",C1:C2000,"<${1010 + i * 10}")`;
    const runs = Array.from({ length: 10 }, (_, i) => book.run(month(i)));
    const total = runs.reduce((sum, x) => sum + Number(x.value), 0);
    expect(total).toBe((2000 * 2001) / 2);
    expect(book.shared.work.cells).toBe(4000);
    // Each part of ten days has 200 rows of the 2,000.
    expect(runs[9]!.steps).toBeLessThan(1500);
    for (const [i, x] of runs.entries()) expect(book.alone(month(i)).value).toBe(x.value);
  });
});

describe('ranges that grow', () => {
  test('a running count and a running sum read each row once', () => {
    const rows = 600;
    const book = pass(sales(rows));
    let steps = 0;
    for (let row = 1; row <= rows; row += 1) {
      const region = REGIONS[row % 4]!;
      const count = book.run(`COUNTIF($A$1:A${row},"${region}")`);
      const sum = book.run(`SUMIF($A$1:A${row},"${region}",$B$1:B${row})`);
      // The rows of one region are r, r + 4, ..., row.
      const n = Math.ceil(row / 4);
      const first = row - 4 * (n - 1);
      expect([count.value, sum.value]).toEqual([String(n), String((n * (first + row)) / 2)]);
      steps += count.steps + sum.steps;
    }
    expect(book.shared.work.cells).toBe(2 * rows);
    expect(book.shared.work.scans).toBe(2);
    // The rows of each region alone would be 45,000 visits.
    expect(steps).toBeLessThan(60 * rows);
  });

  test('a shorter range after a longer one uses its own rows', () => {
    const book = pass(sales(40));
    expect(book.run('SUMIF(A1:A40,"North",B1:B40)').value).toBe('220');
    expect(book.run('SUMIF(A1:A20,"North",B1:B20)').value).toBe('60');
    expect(book.run('SUMIF(A21:A40,"North",B21:B40)').value).toBe('160');
    expect(book.run('COUNTIF(A3:A9,"North")').value).toBe('2');
    expect(book.shared.work.cells).toBe(80);
  });

  test('new cells of known numbers change the counts of a sorted range', () => {
    const cells: Record<string, MemoryCell> = {};
    for (let row = 1; row <= 60; row += 1) cells['A' + row] = (row * 7) % 20;
    const book = pass(cells);
    // Each value from 0 to 19 is in two rows of the first 40, and in three rows of all 60.
    for (let n = 0; n < 12; n += 1)
      expect(book.run(`COUNTIF(A1:A40,">${n}")`).value).toBe(String(2 * (19 - n)));
    for (let n = 0; n < 12; n += 1)
      expect(book.run(`COUNTIF(A1:A60,">${n}")`).value).toBe(String(3 * (19 - n)));
    expect(book.run('COUNTIF(A5:A24,">=10")').value).toBe('10');
  });

  test('a range never makes a scan read a cell between two ranges', () => {
    const book = pass({ A1: 1, A2: 1, A5: { f: 'Z1' }, A8: 1, A9: 1 });
    expect(book.run('COUNTIF(A1:A2,1)').value).toBe('2');
    // A5 waits for its result. It is in neither range.
    expect(book.run('COUNTIF(A8:A9,1)').value).toBe('2');
    expect(book.shared.work.scans).toBe(2);
  });
});

describe('one pass', () => {
  const cells = { A1: 1, A2: { f: 'Z1' }, A3: 1, B1: 10, B2: 20, B3: 40 };

  test('a cell that waits is read again, and a cell with a result is not', () => {
    const book = pass(cells);
    const waiting = book.run('SUMIF(A1:A3,1,B1:B3)');
    expect(waiting.value).toBe('input-not-calculated A2');
    // The whole range is an input, so the next order puts A2 first.
    expect(waiting.reads).toEqual(['0,0,2,0']);
    book.results.set(cellKey(1, 0), { kind: 'number', value: 1 });
    expect(book.run('SUMIF(A1:A3,1,B1:B3)').value).toBe('70');
    expect(book.shared.work.cells).toBe(7);
  });

  test('two passes share nothing', () => {
    const first = pass(cells);
    first.results.set(cellKey(1, 0), { kind: 'number', value: 1 });
    expect(first.run('SUMIF(A1:A3,1,B1:B3)').value).toBe('70');
    const second = pass(cells);
    second.results.set(cellKey(1, 0), { kind: 'number', value: 5 });
    expect(second.run('SUMIF(A1:A3,1,B1:B3)').value).toBe('50');
    expect(second.shared.work.scans).toBe(2);
  });

  test('a cell with no result stops each reader at that cell, and no other reader', () => {
    const book = pass(cells);
    book.results.set(cellKey(1, 0), unsupported('circular-reference'));
    for (let i = 0; i < 2; i += 1) {
      const x = book.run('SUMIF(A1:A3,1,B1:B3)');
      expect(x.value).toBe('input-not-calculated A2');
      expect(x.reads).toEqual(['0,0,1,0']);
    }
    expect(book.run('SUMIF(A3:A3,1,B3:B3)').value).toBe('40');
    expect(book.run('SUMIF(B1:B3,">10",A1:A3)').value).toBe('input-not-calculated A2');
  });

  test('a result that depends on a part of the target reports that part only', () => {
    const book = pass({ A1: 1, A2: 1, A3: 1, B1: 10, B2: 'text', B3: 40 });
    for (let i = 0; i < 2; i += 1) {
      const x = book.run('SUMIF(A1:A3,1,B1:B3)');
      expect(x.value).toBe('function-not-calculated SUMIF');
      expect(x.reads).toEqual(['0,0,2,0', '0,1,1,1']);
    }
  });

  test('a call keeps the sheet order of its additions', () => {
    // 1e16 + 1 is 1e16, so another order gives another sum.
    const book = pass({ A1: 'a', A2: 'A', A3: 'a', A4: 'A', B1: 1e16, B2: 1, B3: -1e16, B4: 1 });
    expect(book.run('SUMIF(A1:A4,"a",B1:B4)').value).toBe('1');
    expect(book.run('SUMIF(A1:A3,"a",B1:B3)').value).toBe('0');
  });
});

describe('limits', () => {
  test('each interrupted call leaves the scans correct', () => {
    const cells = sales(40);
    const text = 'SUMIFS(B1:B40,A1:A40,"North",C1:C40,">=1050",C1:C40,"<1090")';
    const expected = pass(cells).run(text);
    for (let cap = 1; cap < expected.steps; cap += 3) {
      const book = pass(cells);
      expect(book.run(text, cap).value).toBe('limit');
      expect(book.run(text).value).toBe(expected.value);
    }
  });

  test('a store starts again at its memory limit with the same results', () => {
    const small = pass(sales(200), 100);
    const large = pass(sales(200));
    for (let row = 1; row <= 40; row += 1) {
      const text = `SUMIF(A1:A200,"${REGIONS[row % 4]}",B1:B200)`;
      expect(small.run(text).value).toBe(large.run(text).value);
    }
    expect(small.shared.work.restarts).toBe(39);
    expect(large.shared.work.restarts).toBe(0);
    // A caller can lower the limit only.
    const raised = pass(sales(200), MAX_SHARED_UNITS * 2);
    expect(raised.run('COUNTIF(A1:A200,"North")').value).toBe('50');
  });

  test('refused calls over one range cost no more than answered calls', () => {
    const cells: Record<string, MemoryCell> = {};
    for (let row = 1; row <= 500; row += 1) {
      cells['A' + row] = `id-${row}`;
      cells['B' + row] = `Jos\u00e9 ${String.fromCharCode(97 + (row % 26))}${'x'.repeat(row % 19)}`;
    }
    const book = pass(cells);
    // A text with a digit can be a number, and an accent can depend on the locale (18.17.2.6).
    book.run('COUNTIF(A1:A500,1)');
    book.run('COUNTIF(B1:B500,"Ann")');
    for (let n = 2; n < 20; n += 1) {
      const digits = book.run(`COUNTIF(A1:A500,${n})`);
      const accents = book.run(`COUNTIF(B1:B500,"${'Ann'.repeat(n)}")`);
      expect(digits.value).toBe('function-not-calculated COUNTIF');
      expect(accents.value).toBe('text-locale');
      expect(digits.steps).toBeLessThan(40);
      expect(accents.steps).toBeLessThan(200);
    }
  });
});
