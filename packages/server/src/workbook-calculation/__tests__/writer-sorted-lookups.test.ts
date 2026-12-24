/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.3.1.40 (x:f, CT_CellFormula), 18.17.7.343 (VLOOKUP) and 18.17.7.204 (MATCH).
import { expect, test } from 'bun:test';
import { rows } from './expensive-inputs';
import { c, error, expected, f, manual, row, session } from './writer-functions';

test('a price column in the current sheet takes one scan per pass', () => {
  const items = 1000;
  const book = session(
    manual([
      {
        name: 'Result',
        rows: rows(items, (i) => [
          c('A' + i, i),
          c('B' + i, 4 * i),
          f('C' + i, `VLOOKUP(${i},A:B,2)`),
        ]),
      },
    ])
  );
  try {
    const first = book.run();
    expect(first.counts.steps).toBeLessThan(15 * items);
    for (let i = 1; i <= items; i++) expect(book.read('C' + i)).toEqual(expected(4 * i));
  } finally {
    book.dispose();
  }
});

test('each row depends on the price it reads from another sheet', () => {
  const items = 1000;
  const key = (i: number) => 1 + (((i - 1) * 23) % items);
  const book = session(
    manual([
      { name: 'Inputs', rows: rows(items, (i) => [c('A' + i, i), c('B' + i, 4 * i)]) },
      { name: 'Result', rows: rows(items, (i) => [f('A' + i, `VLOOKUP(${key(i)},Inputs!A:B,2)`)]) },
    ])
  );
  const verify = (price: number) => {
    for (let i = 1; i <= items; i++) {
      expect(book.read('A' + i)).toEqual(expected(key(i) === 1 ? price : 4 * key(i)));
    }
  };
  try {
    const first = book.run();
    // Reading the sheet name also costs one step per character in every formula.
    expect(first.counts.steps).toBeLessThan((15 + 'Inputs'.length) * items);
    verify(4);
    book.edit('B1', { type: 'number', value: 15 });
    expect(book.run().counts).toMatchObject({ evaluations: 1, reused: items - 1 });
    verify(15);
    expect(book.run({ kind: 'full' }).counts.current).toBe(items);
    verify(15);
    book.undo();
    expect(book.run().counts.evaluations).toBe(1);
    verify(4);
    book.redo();
    book.run({ kind: 'rebuild' });
    verify(15);
    expect(book.save().incomplete).toBe(false);
  } finally {
    book.dispose();
  }
});

test('a shared key column keeps the first occupied row and the actual return column', () => {
  const table = (factor: number) =>
    [2, 4, 8]
      .map((n, i) =>
        row(i + 3, [c('A' + (i + 3), n), c('B' + (i + 3), n * factor), c('C' + (i + 3), n * 3)])
      )
      .join('');
  const tableLookups = [
    'VLOOKUP(8,Inputs!A:B,2)',
    'VLOOKUP(1,Inputs!A:B,2)',
    'VLOOKUP(3,Inputs!A:B,2)',
    'VLOOKUP(7,Inputs!A:C,3,TRUE)',
    'VLOOKUP(11,Inputs!A:B,2)',
    'VLOOKUP(4,Other!A:B,2)',
    'VLOOKUP(3,Inputs!A:B,2,FALSE)',
    'VLOOKUP(3,Inputs!A4:B5,2)',
    'VLOOKUP(9,Inputs!A3:B4,2)',
  ];
  const book = session(
    manual([
      { name: 'Inputs', rows: table(5) },
      { name: 'Other', rows: table(9) },
      {
        name: 'Result',
        rows: rows(tableLookups.length, (i) => [f('A' + i, tableLookups[i - 1]!)]),
      },
    ])
  );
  const na = error('#N/A');
  const answers = () => tableLookups.map((_, i) => book.read('A' + (i + 1)));
  try {
    book.run();
    expect(answers()).toEqual([40, na, 10, 12, 40, 36, na, na, 20].map(expected));
    // A new leading key changes a previous miss. Other sheets stay independent.
    book.edit('A2', { type: 'number', value: 1 });
    book.edit('B2', { type: 'number', value: 6 });
    book.run();
    expect(answers()).toEqual([40, 6, 10, 12, 40, 36, na, na, 20].map(expected));
    book.edit('A6', { type: 'number', value: 7 });
    book.run();
    for (const i of [1, 2, 3, 4, 5])
      expect(book.read('A' + i)).toMatchObject({ kind: 'unsupported', reason: 'unsorted-lookup' });
    expect(book.read('A6')).toEqual(expected(36));
    expect(book.read('A9')).toEqual(expected(20));
    book.undo();
    book.run();
    expect(answers()).toEqual([40, 6, 10, 12, 40, 36, na, na, 20].map(expected));
  } finally {
    book.dispose();
  }
});

test('a partial scan never supplies a later lookup', () => {
  for (const last of [row(4, [c('A4', 4)]), row(4, [c('A4', 'text')]), row(5, [c('A5', 8)])]) {
    const book = session(
      manual([
        {
          name: 'Inputs',
          rows: row(2, [c('A2', 2), c('B2', 10)]) + row(3, [c('A3', 4), c('B3', 20)]) + last,
        },
        {
          name: 'Result',
          rows: row(1, [f('A1', 'VLOOKUP(2,Inputs!A:B,2)'), f('B1', 'VLOOKUP(4,Inputs!A:B,2)')]),
        },
      ])
    );
    try {
      book.run();
      for (const cell of ['A1', 'B1'])
        expect(book.read(cell)).toMatchObject({ kind: 'unsupported', reason: 'unsorted-lookup' });
    } finally {
      book.dispose();
    }
  }
});

test('ascending positions in a price list reuse one scan and follow a changed key', () => {
  const count = 2000;
  const book = session(
    manual([
      {
        name: 'Result',
        rows: rows(count, (i) => [c('A' + i, 2 * i), f('B' + i, `MATCH(${2 * i + 1},A:A,1)`)]),
      },
    ])
  );
  try {
    const check = (changed: boolean) => {
      const run = book.run();
      expect(run.diagnostic).toBeNull();
      expect(run.counts.evaluations).toBe(count);
      expect(run.counts.steps).toBeLessThan(12 * count);
      for (let i = 1; i <= count; i++) {
        expect(book.read('B' + i)).toEqual(expected(changed && i === 999 ? 1000 : i));
      }
    };
    check(false);
    // 1999 is now an exact hit. Its predecessor still sorts before it.
    book.edit('A1000', { type: 'number', value: 1999 }, 'Result');
    check(true);
    book.undo();
    check(false);
  } finally {
    book.dispose();
  }
});

test('a position shares only ascending numeric columns and counts leading empty rows', () => {
  const keys = [2, 3, 4, 900, 901, 919];
  const checks = [
    ['VLOOKUP(880,Inputs!A:B,2)', 40],
    ['MATCH(880,Inputs!A:A)', 5],
    ['MATCH(901,Inputs!A:A,1)', 7],
    ['MATCH(903,Inputs!A:A)', 7],
    ['MATCH(1,Inputs!A:A,1)', error('#N/A')],
    ['MATCH(999,Inputs!A:A)', 8],
    ['MATCH(880,Inputs!A3:A8)', 3],
    ['MATCH(880,Inputs!A:A,0)', error('#N/A')],
    ['MATCH(880,Inputs!A4:B4,1)', 2],
    ['MATCH(20,Inputs!D1:D3,-1)', 2],
    ['MATCH(30,Inputs!D1:D3,0)', 1],
  ] as const;
  const book = session(
    manual([
      {
        name: 'Inputs',
        rows: rows(8, (i) => [
          ...(i < 3 ? [] : [c('A' + i, keys[i - 3]!), c('B' + i, 10 * keys[i - 3]!)]),
          ...(i > 3 ? [] : [c('D' + i, 40 - 10 * i)]),
        ]),
      },
      { name: 'Result', rows: rows(checks.length, (i) => [f('A' + i, checks[i - 1]![0])]) },
    ])
  );
  try {
    book.run();
    for (const [i, [, value]] of checks.entries())
      expect(book.read('A' + (i + 1))).toEqual(expected(value));
    book.edit('A5', { type: 'number', value: 3 });
    book.run();
    for (const ref of ['A1', 'A2', 'A3', 'A4', 'A5', 'A6', 'A7']) {
      expect(book.read(ref)).toMatchObject({ kind: 'unsupported', reason: 'unsorted-lookup' });
    }
  } finally {
    book.dispose();
  }
});

test('a wide interval can overflow a position estimate without changing the answer', () => {
  const book = session(
    manual([
      {
        name: 'Result',
        rows:
          row(1, [c('A1', -1e308), f('B1', 'MATCH(1,A1:A4,1)')]) +
          row(2, [c('A2', 2), f('B2', 'MATCH(9E307,A1:A4,1)')]) +
          row(3, [c('A3', 5), f('B3', 'MATCH(3,A1:A4,1)')]) +
          row(4, [c('A4', 1e308)]),
      },
    ])
  );
  try {
    book.run();
    expect(['B1', 'B2', 'B3'].map((ref) => book.read(ref))).toEqual([1, 3, 2].map(expected));
  } finally {
    book.dispose();
  }
});
