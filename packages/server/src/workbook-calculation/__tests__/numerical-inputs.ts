/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
// A calculation uses the same date base after saving and reopening:
// ECMA-376 Part 1, 18.2.28 (x:workbookPr, CT_WorkbookPr) and Part 4, 15.3.4.
import { expect } from 'bun:test';
import type { FormulaError } from '../../formula/formula-values';
import { c, row, error, expected, session, workbook } from './writer-functions';
type Answer = number | FormulaError;
type Revision = { readonly ref: string; readonly value: number; readonly after: Answer };
function series(date1904: boolean) {
  const shift = date1904 ? 1462 : 0;
  const values = [
    [1, 2, 3, 4, 5],
    [5, 7, 9, 11, 13],
    [2, 2, 4, 8, 16],
    [-64, 0, 100, 0, 0],
    [42005, 42370, 42735, 43100, 43465].map((d) => d - shift),
    [0.125, 0.25, 0.375, 0.25, 0],
    [0, 2, 6, 2, 0],
    [-3, -1, 1, 3, 5],
    ['2', true, false, '#N/A', '#VALUE!'],
    [2, 3, 5, 7, 11],
    [3, 5, 7, 11, 13],
    [36894, 37075, 37259, 37440, 37624].map((d) => d - shift),
    [0.125, 0.25, 0.5, 1, 2],
    [100, 200, 300, 500, 1000],
    [4, 8, 16, 32, 64],
    [1, null, 9, 1, 3],
    [2, -1, -2, -1, 2],
  ];
  return [1, 2, 3, 4, 5]
    .map((i) =>
      row(
        i,
        values.flatMap((column, k) => {
          const value = column[i - 1];
          if (value === null || value === undefined) return [];
          const ref = String.fromCharCode(65 + k) + i;
          return [
            typeof value === 'string' && value.startsWith('#')
              ? c(ref, value, { t: 'e' })
              : c(ref, value),
          ];
        })
      )
    )
    .join('');
}

function input(formula: string, date1904: boolean) {
  return workbook(formula, [{ name: 'Inputs', rows: series(date1904) }], date1904);
}

export function check(
  formula: string,
  wanted: Answer,
  tolerance = 0,
  revision?: Revision,
  date1904 = false,
  rows?: string
) {
  const book = session(
    rows === undefined
      ? input(formula, date1904)
      : workbook(formula, [{ name: 'Inputs', rows }], date1904)
  );
  function verify(value: Answer) {
    const completed = book.run();
    expect(completed.counts.evaluations).toBeGreaterThan(0);
    expect(completed.diagnostic).toBeNull();
    const answer = book.read();
    if (typeof value === 'number' && answer.kind === 'number' && tolerance > 0)
      expect(Math.abs(answer.value - value)).toBeLessThanOrEqual(tolerance);
    else expect(answer).toEqual(typeof value === 'number' ? expected(value) : error(value));
    const saved = book.save();
    expect(saved).toMatchObject({ incomplete: false, caches: 'current', written: 1 });
    const copy = session(saved.bytes);
    try {
      expect(copy.ledger.published()).toBeNull();
      expect(copy.live().calc).toEqual({ fullCalcOnLoad: false, calcCompleted: true });
      expect(copy.stored()).toMatchObject({ kind: 'formula', text: formula, stored: answer });
      copy.run({ kind: 'rebuild' });
      expect(copy.read()).toEqual(answer);
    } finally {
      copy.dispose();
    }
    return answer;
  }
  try {
    expect(book.ledger.published()).toBeNull();
    expect(book.stored()).toMatchObject({
      kind: 'formula',
      text: formula,
      stored: expected(987654),
    });
    const initial = verify(wanted);
    if (revision) {
      book.edit(revision.ref, { type: 'number', value: revision.value });
      expect(book.ledger.cell('Result', 0, 0).state).not.toBe('current');
      const updated = verify(revision.after);
      if (revision.after === wanted) expect(updated).toEqual(initial);
      else expect(updated).not.toEqual(initial);
      book.undo();
      expect(book.ledger.cell('Result', 0, 0).state).not.toBe('current');
      expect(verify(wanted)).toEqual(initial);
    }
  } finally {
    book.dispose();
  }
}

export function refuse(formula: string, subject: string) {
  const book = session(input(formula, false));
  try {
    expect(book.run().result.complete).toBe(false);
    expect(book.read()).toMatchObject({
      kind: 'unsupported',
      reason: 'function-not-calculated',
      subject,
    });
    const saved = book.save();
    expect(saved.incomplete).toBe(true);
    const copy = session(saved.bytes);
    try {
      expect(copy.live().calc).toEqual({ fullCalcOnLoad: true, calcCompleted: false });
      expect(copy.stored()).toMatchObject({
        kind: 'formula',
        text: formula,
        stored: expected(987654),
      });
    } finally {
      copy.dispose();
    }
  } finally {
    book.dispose();
  }
}
