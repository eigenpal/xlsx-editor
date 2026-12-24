/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Workbooks with expensive calls next to unrelated totals. Read each result through the
// writer, a save and a rebuild of the saved copy (x:f, CT_CellFormula, 18.3.1.40, and x:v,
// ST_Xstring, 18.3.1.96). The number of results depends on the cost of a function, so these
// checks accept a correct number or a refusal with a reason. They accept no failed run.
import { expect } from 'bun:test';
import { MAX_RUN_STEPS } from '../../formula-engine/engine-limits';
import { c, expected, f, manual, row, session } from './writer-functions';

export const rows = (count: number, cells: (i: number) => string[]) =>
  Array.from({ length: count }, (_, i) => row(i + 1, cells(i + 1))).join('');

export interface Expensive {
  /** The rows of the sheet `Inputs`. `D1:D3` holds 4, 5 and 6 for the unrelated formulas. */
  readonly data: string;
  readonly formulas: readonly string[];
  /** The exact result of each formula, or a bound that a number must satisfy. */
  readonly value: (index: number) => number | ((actual: number) => boolean);
  /** The function that a refusal names. By default, the first function of the formula. */
  readonly subject?: string;
  /** The reason of a refusal. A function with a fixed limit of its own keeps its reason. */
  readonly reason?: 'work-limit' | 'function-not-calculated';
}
const unrelated = [c('D1', 4), c('D2', 5), c('D3', 6)];
export const inputs = (count: number, cells: (i: number) => string[]) =>
  rows(count, (i) => [...cells(i), ...(i <= 3 ? [unrelated[i - 1]!] : [])]);

export function open({ data, formulas }: Expensive) {
  return session(
    manual([
      // The expensive formulas come first in sheet order and in the dependency order.
      { name: 'Result', rows: rows(formulas.length, (i) => [f('A' + i, formulas[i - 1]!)]) },
      { name: 'Inputs', rows: data },
      {
        name: 'Totals',
        rows: row(1, [
          f('A1', '1+1'),
          f('B1', 'SUM(Inputs!D1:D3)'),
          f('C1', 'B1*2'),
          f('D1', 'Result!A1+0'),
        ]),
      },
    ])
  );
}
type Book = ReturnType<typeof open>;

/** Check the unrelated totals and each expensive result. Return how many have a number. */
export function verify(
  book: Book,
  { formulas, value, subject, reason = 'work-limit' }: Omit<Expensive, 'data'>,
  total = 15
) {
  expect(book.read('A1', 'Totals')).toEqual(expected(2));
  expect(book.read('B1', 'Totals')).toEqual(expected(total));
  expect(book.read('C1', 'Totals')).toEqual(expected(2 * total));
  let current = 0;
  formulas.forEach((formula, i) => {
    const result = book.read('A' + (i + 1));
    if (result.kind === 'number') {
      const want = value(i);
      if (typeof want === 'number') expect(result.value).toBe(want);
      else expect(want(result.value)).toBe(true);
      current++;
    } else
      expect(result).toEqual({
        kind: 'unsupported',
        reason,
        subject: subject ?? /^[A-Z]+/.exec(formula)![0],
      });
  });
  const reader = book.read('D1', 'Totals');
  const first = book.read('A1');
  if (first.kind === 'number') expect(reader).toEqual(first);
  else
    expect(reader).toEqual({
      kind: 'unsupported',
      reason: 'input-not-calculated',
      subject: 'Result!A1',
    });
  return current;
}

/** Calculate, save, reopen and rebuild. Return the count of numbers. */
export function isolate(input: Expensive, minimum = 0) {
  const book = open(input);
  try {
    const run = book.run();
    expect(run.counts.steps).toBeLessThanOrEqual(run.counts.passes * MAX_RUN_STEPS);
    const current = verify(book, input);
    expect(current).toBeGreaterThanOrEqual(minimum);
    const complete = current === input.formulas.length;
    expect(run.result.complete).toBe(complete);
    const saved = book.save();
    expect(saved.incomplete).toBe(!complete);
    const copy = session(saved.bytes);
    try {
      expect(copy.live().calc).toEqual({ fullCalcOnLoad: !complete, calcCompleted: complete });
      expect(copy.stored('B1', 'Totals')).toMatchObject({ stored: expected(15) });
      // A refused call keeps the value that the file had. It never stores a wrong result.
      input.formulas.forEach((text, i) => {
        const result = book.read('A' + (i + 1));
        const stored = result.kind === 'number' ? result : expected(987654);
        expect(copy.stored('A' + (i + 1))).toMatchObject({ text, stored });
      });
      copy.run({ kind: 'rebuild' });
      expect(verify(copy, input)).toBe(current);
    } finally {
      copy.dispose();
    }
    return current;
  } finally {
    book.dispose();
  }
}
