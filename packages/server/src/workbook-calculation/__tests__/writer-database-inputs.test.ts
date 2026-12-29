/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The inputs of a database call are the labels, the field column and the condition columns
// (ECMA-376 Part 1, 18.17.7.77), so another column of the database can read the result.
import { expect, test } from 'bun:test';
import { c, f, manual, row, session } from './writer-functions';

const number = (value: number) => ({ kind: 'number' as const, value });

const file = (total: string) =>
  manual([
    {
      name: 'Inputs',
      rows:
        row(1, [c('A1', 'Key'), c('B1', 'Amt'), c('C1', 'Share'), c('F1', 'Key'), f('G1', total)]) +
        row(2, [c('A2', 'x'), c('B2', 1), f('C2', 'B2/G1'), c('F2', '=x')]) +
        row(3, [c('A3', 'y'), c('B3', 7), f('C3', 'B3/G1')]) +
        row(4, [c('A4', 'x'), c('B4', 3), f('C4', 'B4/G1')]),
    },
  ]);

test('a column of the database can hold the share of its total', () => {
  const book = session(file('DSUM(A1:C4,"Amt",F1:F2)'));
  const read = () => ['G1', 'C2', 'C3', 'C4'].map((ref) => book.read(ref, 'Inputs'));
  try {
    book.run();
    expect(read()).toEqual([number(4), number(0.25), number(1.75), number(0.75)]);
    book.edit('A3', { type: 'string', value: 'x' });
    book.run();
    expect(read()).toEqual([number(11), number(1 / 11), number(7 / 11), number(3 / 11)]);
    book.edit('B4', { type: 'number', value: 12 });
    book.run();
    expect(read()).toEqual([number(20), number(0.05), number(0.35), number(0.6)]);
    // The criteria now select by the share, so the total reads its own result.
    book.edit('F1', { type: 'string', value: 'Share' });
    book.edit('F2', { type: 'string', value: '>0' });
    book.run();
    expect(book.read('G1', 'Inputs')).toMatchObject({ reason: 'circular-reference' });
    book.undo();
    book.undo();
    book.run();
    expect(read()).toEqual([number(20), number(0.05), number(0.35), number(0.6)]);
  } finally {
    book.dispose();
  }
});

test('a total of the field that reads it stays a circular reference', () => {
  const book = session(file('DSUM(A1:C4,"Share",F1:F2)'));
  try {
    book.run();
    expect(book.read('G1', 'Inputs')).toMatchObject({ reason: 'circular-reference' });
  } finally {
    book.dispose();
  }
});
