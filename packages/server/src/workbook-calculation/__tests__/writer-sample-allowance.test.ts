/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Sample statistics and matrices next to unrelated totals: ECMA-376 Part 1, 18.17.7.299
// (STDEV), 18.17.7.188 (KURT), 18.17.7.49 (CORREL), 18.17.7.327 (TRANSPOSE) and 18.17.7.215
// (MINVERSE).
import { expect, test } from 'bun:test';
import { formatCellRef } from '@xlsx-editor.dev/core/store';
import { inputs, isolate, rows } from './expensive-inputs';
import { c, expected, f, manual, row, session } from './writer-functions';

const near = (want: number) => (actual: number) => Math.abs(actual - want) <= 1e-9;
/** The values 1 and 3 in turn, with a mean of 2 and squared differences of 1. */
const pairs = (count: number) =>
  inputs(count, (i) => [c('A' + i, i % 2 ? 1 : 3), c('B' + i, i % 2)]);
const deviation = (count: number) => near(Math.sqrt(count / (count - 1)));

test('STDEV over 50,000 cells keeps the unrelated totals', () => {
  isolate({
    data: pairs(50_000),
    formulas: ['STDEV(Inputs!A1:A50000)'],
    value: () => deviation(50_000),
  });
}, 60_000);

test('eight STDEV calls over 5,000 rows keep the unrelated totals', () => {
  isolate(
    {
      data: pairs(5000),
      formulas: Array.from({ length: 8 }, () => 'STDEV(Inputs!A1:A5000)'),
      value: () => deviation(5000),
    },
    6
  );
}, 60_000);

test('one refused statistic leaves work for the smaller calls after it', () => {
  isolate(
    {
      data: pairs(60_000),
      formulas: [
        'STDEV(Inputs!A1:A60000)',
        ...Array.from({ length: 20 }, () => 'STDEV(Inputs!A1:A100)'),
        'CORREL(Inputs!A1:A200,Inputs!B1:B200)',
      ],
      value: (i) => (i === 0 ? deviation(60_000) : i === 21 ? near(-1) : deviation(100)),
    },
    21
  );
}, 60_000);

test('a transposed column reference keeps the unrelated totals', () => {
  isolate({
    data: pairs(3),
    formulas: ['SUM(TRANSPOSE(Inputs!A:A))'],
    value: () => 5,
    subject: 'TRANSPOSE',
    reason: 'function-not-calculated',
  });
});

test('the inverse of a matrix of 30 rows keeps the unrelated totals', () => {
  // The matrix is diagonal, so its inverse is known. The unrelated cells are above it.
  const size = 30;
  const matrix = Array.from({ length: size }, (_, i) =>
    row(
      i + 11,
      Array.from({ length: size }, (_, col) =>
        c(formatCellRef({ row: i + 10, col }), col === i ? 4 : 0)
      )
    )
  ).join('');
  isolate({
    data: inputs(3, (i) => [c('A' + i, i)]) + matrix,
    formulas: ['INDEX(MINVERSE(Inputs!A11:AD40),1,1)'],
    value: () => 0.25,
    subject: 'MINVERSE',
  });
}, 60_000);

test('an edit that selects a large array keeps its sibling formula, with undo and redo', () => {
  const book = session(
    manual([
      { name: 'Inputs', rows: row(1, [c('A1', 3), c('B1', 2)]) + row(2, [c('A2', 4)]) },
      {
        name: 'Result',
        rows: row(1, [
          f('A1', 'IF(Inputs!B1>5,SUM(TRANSPOSE(Inputs!A:A)),1)'),
          f('B1', 'Inputs!B1*2'),
          f('C1', 'A1+B1'),
        ]),
      },
    ])
  );
  try {
    const small = () => {
      expect(book.run().result.complete).toBe(true);
      expect(book.read('A1')).toEqual(expected(1));
      expect(book.read('B1')).toEqual(expected(4));
      expect(book.read('C1')).toEqual(expected(5));
      expect(book.save().incomplete).toBe(false);
    };
    const large = () => {
      const { result } = book.run();
      expect(book.read('B1')).toEqual(expected(18));
      const selected = book.read('A1');
      if (selected.kind === 'number') expect(selected.value).toBe(7);
      else {
        expect(selected).toMatchObject({ subject: 'TRANSPOSE' });
        expect(book.read('C1')).toMatchObject({ reason: 'input-not-calculated', subject: 'A1' });
        expect(result.complete).toBe(false);
        const saved = book.save();
        expect(saved.incomplete).toBe(true);
        const copy = session(saved.bytes);
        expect(copy.stored('B1')).toMatchObject({ stored: expected(18) });
        expect(copy.live().calc.fullCalcOnLoad).toBe(true);
        copy.dispose();
      }
    };
    small();
    book.edit('B1', { type: 'number', value: 9 });
    large();
    book.undo();
    small();
    book.redo();
    large();
  } finally {
    book.dispose();
  }
});

test('12,500 small formulas keep their results next to ten statistics', () => {
  const count = 12_500;
  const book = session(
    manual([
      { name: 'Inputs', rows: pairs(5000) },
      { name: 'Result', rows: rows(count, (i) => [f('A' + i, `${i}+1`)]) },
      { name: 'Totals', rows: rows(10, (i) => [f('A' + i, 'STDEV(Inputs!A1:A5000)')]) },
    ])
  );
  try {
    book.run();
    for (let i = 1; i <= count; i++) expect(book.read('A' + i)).toEqual(expected(i + 1));
    let current = 0;
    for (let i = 1; i <= 10; i++) {
      const result = book.read('A' + i, 'Totals');
      if (result.kind === 'number') {
        expect(deviation(5000)(result.value)).toBe(true);
        current++;
      } else expect(result).toMatchObject({ subject: 'STDEV' });
    }
    expect(current).toBeGreaterThanOrEqual(6);
  } finally {
    book.dispose();
  }
}, 60_000);
