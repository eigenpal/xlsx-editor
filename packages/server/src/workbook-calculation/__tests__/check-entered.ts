/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// An entered x:f (CT_CellFormula, 18.3.1.40) has no cached x:v
// (ST_Xstring, 18.3.1.96) until its authorized calculation. Exercise
// the edit protocol separately from calls imported in the original file.
import { expect } from 'bun:test';
import { expected, session, workbook, type Expected } from './writer-functions';

export function checkEntered(input: string, storedText: string, value: Expected) {
  const book = session(workbook('4+4'));
  try {
    const answer = expected(value);
    book.edit('A1', { type: 'formula', text: input }, 'Result');
    const entered = { kind: 'formula', text: storedText, stored: null };
    expect(book.stored()).toMatchObject(entered);
    expect(() => book.save()).toThrow('calculation-required');
    const stale = session(book.save('stale-save').bytes);
    try {
      expect(stale.stored()).toMatchObject(entered);
      expect(stale.ledger.published()).toBeNull();
    } finally {
      stale.dispose();
    }
    expect(book.run().result.complete).toBe(true);
    expect(book.read()).toEqual(answer);
    book.undo();
    expect(book.run().result.complete).toBe(true);
    expect(book.read()).toEqual(expected(8));
    book.redo();
    expect(book.run().result.complete).toBe(true);
    expect(book.read()).toEqual(answer);
    const copy = session(book.save().bytes);
    try {
      expect(copy.stored()).toMatchObject({ text: storedText, stored: answer });
      expect(copy.run({ kind: 'rebuild' }).result.complete).toBe(true);
      expect(copy.read()).toEqual(answer);
    } finally {
      copy.dispose();
    }
  } finally {
    book.dispose();
  }
}
