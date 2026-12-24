/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A restored x:row (CT_Row, ECMA-376 Part 1, 18.3.1.73) can include
// x:c with x:f (CT_Cell, CT_CellFormula, 18.3.1.4 and 18.3.1.40).
import { expect, test } from 'bun:test';
import { columnLetters } from '@xlsx-editor.dev/core/store';
import { GraphBudget } from '../budget';
import { c, expected, f, manual, row, session } from './writer-functions';

function make(count = 1024) {
  const rows = [];
  for (let i = 1; i <= count; i++) {
    const n = i === count ? 1048576 : i;
    rows.push(row(n, [c('A' + n, i), f('B' + n, '1/A' + n)]));
  }
  return session(manual([{ name: 'Inputs', rows: rows.join('') }]));
}

const number = (value: number) => ({ type: 'number' as const, value });

test('undo and redo of one value preserve the order of other formula results', () => {
  const book = make();
  const first = book.run().result;
  book.edit('A1048576', number(0));
  const changed = book.run().result;
  const counters = book.ledger.counters();
  for (const command of ['undo', 'redo', 'undo', 'redo'] as const) {
    book[command]();
    const next = book.run(undefined, new GraphBudget({ visits: 512 }));
    const undo = command === 'undo';
    expect(next.counts).toMatchObject({ evaluations: 1, reused: 1023, errors: undo ? 0 : 1 });
    expect(next.result.counts.scanned).toBe(0);
    expect(next.result.snapshot).toBe(book.live());
    expect([...next.result.outcomes()]).toEqual([...(undo ? first : changed).outcomes()]);
  }
  expect(book.ledger.counters().scanned).toBe(counters.scanned);
  expect(first.proof.get('Inputs', 1048575, 1)).toEqual(expected(1 / 1024));
  const other = session(book.save().bytes);
  expect(other.stored('B1048576', 'Inputs')).toMatchObject({ stored: { kind: 'error' } });
  expect([...other.run({ kind: 'rebuild' }).result.outcomes()]).toEqual([...changed.outcomes()]);
  other.dispose();
  book.dispose();
});

test('creating and removing a row of literals also checks the previous row index', () => {
  const book = make();
  book.run();
  book.edit('A4500', number(23));
  book.run();
  for (const command of ['undo', 'redo'] as const) {
    book[command]();
    const next = book.run(undefined, new GraphBudget({ visits: 512 }));
    expect(next.counts).toMatchObject({ evaluations: 0, reused: 1024 });
    expect(next.result.counts.scanned).toBe(0);
  }
  book.dispose();
});

test('a formula inserted, replaced or deleted on the restored row requires a fresh scan', () => {
  for (const [ref, value] of [
    ['C2', { type: 'formula', text: 'B2+1' }],
    ['B2', { type: 'formula', text: 'A2*2' }],
    ['B2', number(4)],
  ] as const) {
    const book = make(520);
    const original = book.run().result;
    book.edit(ref, value);
    const change = book.run().result;
    for (const command of ['undo', 'redo'] as const) {
      book[command]();
      const next = book.run().result;
      expect(next.counts.scanned).toBeGreaterThanOrEqual(519);
      const baseline = command === 'undo' ? original : change;
      expect([...next.outcomes()]).toEqual([...baseline.outcomes()]);
    }
    book.dispose();
  }
});

test('undoing a value change cannot reuse an unrelated publication', () => {
  const book = make();
  const previous = book.run().result;
  book.edit('A2', number(4));
  book.run();
  book.edit('A3', number(6));
  book.undo();
  const last = book.run().result;
  expect(last.counts.scanned).toBeGreaterThanOrEqual(1024);
  expect(last.proof.get('Inputs', 1, 1)).toEqual(expected(0.25));
  expect(previous.proof.get('Inputs', 1, 1)).toEqual(expected(0.5));
  expect([...last.outcomes()]).toEqual([...book.run({ kind: 'rebuild' }).result.outcomes()]);
  book.dispose();
});

test('a wide row keeps the full scan when either side exceeds the local proof limit', () => {
  for (const columns of [255, 256]) {
    const literals = Array.from({ length: columns }, (_, i) => c(columnLetters(i + 1) + '1', i));
    const results = Array.from({ length: 520 }, (_, i) =>
      row(i + 1, [f('A' + (i + 1), i === 519 ? 'Inputs!XFD1+519' : 'Inputs!A1+' + i)])
    );
    const book = session(
      manual([
        { name: 'Inputs', rows: row(1, literals) },
        { name: 'Result', rows: results.join('') },
      ])
    );
    book.run();
    book.edit('XFD1', number(4));
    book.run();
    for (const command of ['undo', 'redo'] as const) {
      book[command]();
      const next = book.run().result;
      if (columns === 255) expect(next.counts.scanned).toBe(0);
      else expect(next.counts.scanned).toBeGreaterThanOrEqual(520);
      expect(book.read('A520')).toEqual(expected(command === 'undo' ? 519 : 523));
    }
    book.dispose();
  }
});
