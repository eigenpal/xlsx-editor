/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.3.1.40 (x:f, CT_CellFormula) and 18.17.7.343 (VLOOKUP).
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
