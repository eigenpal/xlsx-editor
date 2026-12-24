/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The reason of a formula that needs too much work, next to a formula that has no result for
// another reason: x:f (CT_CellFormula, ECMA-376 Part 1, 18.3.1.40), SUMIF (18.17.7.307). A save
// keeps the stored x:v of both (ST_Xstring, 18.3.1.96).
import { expect, test } from 'bun:test';
import { MAX_RUN_STEPS } from '../../formula-engine/engine-limits';
import { inputs } from './expensive-inputs';
import { c, expected, f, manual, row, session } from './writer-functions';

const region = (i: number) => (i % 5 ? 'South' : 'North');
const ROWS = 5000;
const CALLS = 400;
/** The total of the North rows from `first`. Each range starts on another row. */
const total = (first: number) => {
  let sum = 0;
  for (let i = first; i <= ROWS; i++) if (region(i) === 'North') sum += i % 13;
  return sum;
};
/** A condition with no single meaning, and a function that never runs. */
const ambiguous = 'SUMIF(Inputs!A1:A9,"=",Inputs!B1:B9)';
const inert = 'CALL("a","b")';
const first = (i: number) => CALLS + 1 - i;
const windows = (i: number) =>
  `SUMIF(Inputs!A${first(i)}:A${ROWS},"North",Inputs!B${first(i)}:B${ROWS})`;

function open(formula: (i: number) => string, other: string) {
  return session(
    manual([
      {
        name: 'Result',
        rows: Array.from({ length: CALLS }, (_, i) =>
          row(i + 1, [
            f('A' + (i + 1), formula(i + 1)),
            ...(i ? [] : [f('B1', other), f('C1', 'SUM(Inputs!D1:D3)')]),
          ])
        ).join(''),
      },
      {
        name: 'Inputs',
        rows: inputs(ROWS, (i) => [c('A' + i, region(i)), c('B' + i, i % 13)]),
      },
    ])
  );
}

test('a work limit has its own reason in the cells, the run and the saved copy', () => {
  const book = open(windows, inert);
  try {
    const run = book.run();
    expect(run.diagnostic).toBe('work-limit');
    expect(book.read('C1')).toEqual(expected(15));
    expect(book.read('B1')).toEqual({
      kind: 'unsupported',
      reason: 'function-not-calculated',
      subject: 'CALL',
    });
    const refused: number[] = [];
    for (let i = 1; i <= CALLS; i++) {
      const result = book.read('A' + i);
      if (result.kind === 'number') expect(result.value).toBe(total(first(i)));
      else {
        expect(result).toEqual({ kind: 'unsupported', reason: 'work-limit', subject: 'SUMIF' });
        refused.push(i);
      }
    }
    expect(refused.length).toBeGreaterThan(0);
    expect(refused.length).toBeLessThan(CALLS);
    // Another request tries the refused formulas again and keeps each result. It keeps the
    // reason while one of them has no result. So does an unrelated edit.
    const results = () =>
      Array.from({ length: CALLS }, (_, i) => book.read('A' + (i + 1)).kind === 'number');
    let before = results();
    const verify = () => {
      const again = book.run();
      expect(again.counts.steps).toBeLessThanOrEqual(MAX_RUN_STEPS);
      expect(again.diagnostic).toBe('work-limit');
      const now = results();
      for (const i of refused)
        if (now[i - 1]) expect(book.read('A' + i)).toEqual(expected(total(first(i))));
      expect(before.every((known, i) => !known || now[i])).toBe(true);
      expect(now.filter(Boolean).length).toBeGreaterThan(before.filter(Boolean).length);
      before = now;
    };
    verify();
    book.edit('D2', { type: 'number', value: 50 });
    verify();
    const last = refused.filter((i) => !before[i - 1]);
    expect(book.read('A' + last[0])).toMatchObject({ reason: 'work-limit' });
    const saved = book.save();
    expect(saved.incomplete).toBe(true);
    // The reason is not part of the file. A new session finds it again from the formulas.
    const copy = session(saved.bytes);
    try {
      expect(copy.stored('A' + last[0])).toMatchObject({ stored: expected(987654) });
      expect(copy.run({ kind: 'rebuild' }).diagnostic).toBe('work-limit');
    } finally {
      copy.dispose();
    }
  } finally {
    book.dispose();
  }
}, 60_000);

test('ranges that start on one row share their reads and stay inside the limit', () => {
  const last = (i: number) => ROWS - CALLS + i;
  const book = open((i) => `SUMIF(Inputs!A1:A${last(i)},"North",Inputs!B1:B${last(i)})`, ambiguous);
  try {
    // Only the ambiguous condition has no result, so the run names no work limit.
    expect(book.run().diagnostic).toBe('unsupported-formula');
    expect(book.read('B1')).toMatchObject({ reason: 'function-not-calculated', subject: 'SUMIF' });
    for (const i of [1, 200, CALLS])
      expect(book.read('A' + i)).toEqual(expected(total(1) - total(last(i) + 1)));
  } finally {
    book.dispose();
  }
}, 60_000);

test('a work limit takes priority over a conversion from text', () => {
  // COUNTIF (ECMA-376 Part 1, 18.17.7.55). The decimal separator needs a locale.
  const book = open(windows, 'COUNTIF(Inputs!B1:B9,">1.2")');
  try {
    expect(book.run().diagnostic).toBe('work-limit');
    expect(book.read('B1')).toMatchObject({ reason: 'text-conversion' });
  } finally {
    book.dispose();
  }
}, 60_000);
