/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { expect, test } from 'bun:test';
import { c, expected, f, manual, row, session } from './writer-functions';

// SUMIF (ECMA-376 Part 1, 18.17.7.307). The condition comes from a cell with
// text that has no single conversion to a number (18.17.2.6).
test('a daily total identifies text, keeps the condition and recovers after correction', () => {
  const formula = 'SUMIF(A2:A3,A2,B2:B3)';
  const book = session(
    manual([
      {
        name: 'Inputs',
        rows:
          row(1, [f('A1', 'C1+0'), f('C1', formula), f('D1', 'SUM(B2:B3)')]) +
          row(2, [c('A2', '2026-12-01'), c('B2', 10)]) +
          row(3, [c('A3', 46357), c('B3', 20)]),
      },
    ])
  );
  try {
    for (let i = 0; i < 2; i++) {
      expect(book.run().diagnostic).toBe('text-conversion');
      expect(book.read('A1', 'Inputs')).toMatchObject({ reason: 'input-not-calculated' });
      expect(book.read('C1', 'Inputs')).toMatchObject({ reason: 'text-conversion' });
      expect(book.read('D1', 'Inputs')).toEqual(expected(30));
    }
    const saved = book.save();
    expect(saved.incomplete).toBe(true);
    const copy = session(saved.bytes);
    try {
      expect(copy.stored('C1', 'Inputs')).toMatchObject({ kind: 'formula', text: formula });
      expect(copy.run().diagnostic).toBe('text-conversion');
    } finally {
      copy.dispose();
    }
    book.edit('A2', { type: 'number', value: 46357 });
    expect(book.run().diagnostic).toBeNull();
    expect(book.read('A1', 'Inputs')).toEqual(expected(30));
    expect(book.read('C1', 'Inputs')).toEqual(expected(30));
    expect(book.save().incomplete).toBe(false);
    book.undo();
    expect(book.run().diagnostic).toBe('text-conversion');
    book.redo();
    expect(book.run().result.complete).toBe(true);
  } finally {
    book.dispose();
  }
});

// CONCATENATE takes text arguments (ECMA-376 Part 1, 18.17.7.46).
test('a conversion to text gives the same notice and a cycle still takes priority', () => {
  const book = session(
    manual([{ name: 'Inputs', rows: row(1, [c('A1', 0.25), f('B1', 'CONCATENATE("Cost ",A1)')]) }])
  );
  try {
    expect(book.run().diagnostic).toBe('text-conversion');
    expect(book.read('B1', 'Inputs')).toMatchObject({ reason: 'text-conversion' });
    book.edit('C1', { type: 'formula', text: 'C1+1' });
    expect(book.run().diagnostic).toBe('circular-reference');
    book.undo();
    expect(book.run().diagnostic).toBe('text-conversion');
  } finally {
    book.dispose();
  }
});
