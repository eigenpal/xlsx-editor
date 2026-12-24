/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The work of the sample and matrix functions in a writer run. One large call, or several, must
// leave enough steps for the other formulas of the workbook (`MAX_RUN_STEPS`), and a call that is
// not calculated must keep its own refusal. ECMA-376 Part 1, 18.17.7.188 (KURT), 18.17.7.195
// (LINEST), 18.17.7.207 (MDETERM), 18.17.7.215 (MINVERSE), 18.17.7.217 (MMULT), 18.17.7.299
// (STDEV), 18.17.7.327 (TRANSPOSE) and 18.17.7.330 (TRIMMEAN).
import { expect, test } from 'bun:test';
import { formatCellRef } from '@xlsx-editor.dev/core/store';
import type { FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import { c, expected, f, manual, row, session } from './writer-functions';

const SLOW = 60_000;
const at = (r: number, col: number) => formatCellRef({ row: r, col });

/** Two-decimal amounts in `rows` by `cols` cells, with a full rank as a matrix. */
function amounts(rows: number, cols: number): FixtureSheet {
  const cell = (r: number, col: number) =>
    c(at(r, col), (((r * 7919 + col * 104729 + r * col * 31) % 99991) + 1) / 100);
  return {
    name: 'Inputs',
    rows: Array.from({ length: rows }, (_, r) =>
      row(
        r + 1,
        Array.from({ length: cols }, (_c, col) => cell(r, col))
      )
    ).join(''),
  };
}

/** Run `formulas` in row 1 of `Result`, then `1+1` in A2. Each value, and that of A2. */
function run(inputs: FixtureSheet, formulas: readonly string[]) {
  const book = session(
    manual([
      inputs,
      {
        name: 'Result',
        rows:
          row(
            1,
            formulas.map((text, i) => f(at(0, i), text))
          ) + row(2, [f('A2', '1+1')]),
      },
    ])
  );
  try {
    book.run();
    return { values: formulas.map((_, i) => book.read(at(0, i))), other: book.read('A2') };
  } finally {
    book.dispose();
  }
}

test(
  'a deviation of 50,000 cells leaves the other formula calculated',
  () => {
    const { values, other } = run(amounts(50_000, 1), ['STDEV(Inputs!A1:A50000)']);
    expect(values[0]!.kind).toBe('number');
    expect(other).toEqual(expected(2));
  },
  SLOW
);

test(
  'eight deviations of 5,000 rows leave the other formula calculated',
  () => {
    const formulas = Array.from(
      { length: 8 },
      (_, i) => `STDEV(Inputs!${at(0, i)}:${at(4999, i)})`
    );
    const { values, other } = run(amounts(5000, 8), formulas);
    expect(values.map((v) => v.kind)).toEqual(formulas.map(() => 'number'));
    expect(other).toEqual(expected(2));
  },
  SLOW
);

test(
  'one large call of each kind stays within a run',
  () => {
    for (const formula of [
      'KURT(Inputs!A1:A25000)',
      'TRIMMEAN(Inputs!A1:A25000,0.1)',
      'CORREL(Inputs!A1:A25000,Inputs!B1:B25000)',
      'INDEX(LINEST(Inputs!A1:A25000,Inputs!B1:B25000),1,1)',
      'INDEX(FREQUENCY(Inputs!A1:A25000,{100,200,300}),4,1)',
    ]) {
      const { values, other } = run(amounts(25_000, 2), [formula]);
      expect([formula, values[0]!.kind]).toEqual([formula, 'number']);
      expect(other).toEqual(expected(2));
    }
  },
  SLOW
);

test(
  'matrices of 30, 50 and 60 rows stay within a run',
  () => {
    const cases: [number, (area: string) => string][] = [
      [30, (area) => `INDEX(MINVERSE(${area}),1,1)`],
      [50, (area) => `MDETERM(${area})`],
      [60, (area) => `INDEX(MMULT(${area},${area}),1,1)`],
    ];
    for (const [n, formula] of cases) {
      const text = formula(`Inputs!A1:${at(n - 1, n - 1)}`);
      const { values, other } = run(amounts(n, n), [text]);
      expect([text, values[0]!.kind]).toEqual([text, 'number']);
      expect(other).toEqual(expected(2));
    }
  },
  SLOW
);

test('a transpose of a whole column refuses its own formula only, before and after an edit', () => {
  const rows = row(1, [c('A1', 1), c('B1', 2)]) + row(2, [c('A2', 2)]) + row(3, [c('A3', 3)]);
  const book = session(
    manual([
      { name: 'Inputs', rows },
      {
        name: 'Result',
        rows: row(1, [
          f('A1', 'IF(Inputs!B1>5,SUM(TRANSPOSE(Inputs!A:A)),1)'),
          f('B1', 'Inputs!B1*2'),
          f('C1', 'SUM(TRANSPOSE(Inputs!A1:A3))'),
        ]),
      },
    ])
  );
  try {
    book.run();
    expect([book.read('A1'), book.read('B1'), book.read('C1')]).toEqual([1, 4, 6].map(expected));
    book.edit('B1', { type: 'number', value: 9 });
    book.run();
    expect(book.read('A1')).toEqual({
      kind: 'unsupported',
      reason: 'function-not-calculated',
      subject: 'TRANSPOSE',
    });
    expect([book.read('B1'), book.read('C1')]).toEqual([18, 6].map(expected));
    book.undo();
    book.run();
    expect([book.read('A1'), book.read('B1')]).toEqual([1, 4].map(expected));
  } finally {
    book.dispose();
  }
});
