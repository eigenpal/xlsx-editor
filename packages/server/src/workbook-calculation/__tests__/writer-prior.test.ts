/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A status read after changing x:c (CT_Cell, ECMA-376 Part 1, 18.3.1.4) can show the
// previous result only for the same x:f (CT_CellFormula, 18.3.1.40). A stored x:v
// (ST_Xstring, 18.3.1.96) cannot establish a current result.
import { expect, test } from 'bun:test';
import { snapshotState } from '../../workbook-source/snapshot';
import { isInputWrite } from '../../workbook-writer/input-write';
import { GraphBudget } from '../budget';
import { c, expected, f, manual, row, session } from './writer-functions';

const amount = (value: number) => ({ type: 'number' as const, value });
const previous = (value: number) => ({ state: 'stale' as const, previous: expected(value) });

function sheet(count: number) {
  const rows: string[] = [];
  for (let i = 1; i <= count; i++) {
    rows.push(row(i, [c('A' + i, i), f('B' + i, 'A' + i + '+1')]));
  }
  return session(manual([{ name: 'Inputs', rows: rows.join('') }]));
}

test('reading old amounts before the next calculation leaves the worksheet keys unbuilt', () => {
  const book = sheet(1024);
  try {
    expect(book.run().counts.current).toBe(1024);
    for (const [action, old, value] of [
      [() => book.edit('A1', amount(8)), 2, 9],
      [book.undo, 9, 2],
      [book.redo, 2, 9],
    ] as const) {
      const before = book.live();
      action();
      const now = book.live();
      const state = snapshotState(now)!;
      expect(state.keys.has(0)).toBe(false);
      expect(book.ledger.cell('Inputs', 0, 1)).toEqual(previous(old));
      expect(book.ledger.cell('Inputs', 1023, 1)).toEqual(previous(1025));
      expect(state.keys.has(0)).toBe(false);
      // Reading a previous result gives the calculation no permission to publish.
      expect(isInputWrite(before, now)).toBe(false);
      const changed = book.run(undefined, new GraphBudget({ visits: 512 }));
      expect(changed.counts).toMatchObject({ evaluations: 1, reused: 1023 });
      expect(book.read('B1', 'Inputs')).toEqual(expected(value));
      expect(book.read('B1024', 'Inputs')).toEqual(expected(1025));
    }
    const copy = session(book.save().bytes);
    try {
      expect(copy.stored('B1', 'Inputs')).toMatchObject({ stored: expected(9) });
      expect(copy.run({ kind: 'rebuild' }).counts.current).toBe(1024);
      expect(copy.read('B1', 'Inputs')).toEqual(expected(9));
    } finally {
      copy.dispose();
    }
  } finally {
    book.dispose();
  }
});

test('a changed or removed formula loses its previous value, including after another input edit', () => {
  const book = sheet(2);
  const at = () => book.ledger.cell('Inputs', 0, 1);
  try {
    book.run();
    book.edit('A1', amount(3));
    expect(at()).toEqual(previous(2));
    book.edit('B1', { type: 'formula', text: 'A1+7' });
    expect(at()).toEqual({ state: 'stale', previous: null });
    book.edit('A1', amount(5));
    expect(at()).toEqual({ state: 'stale', previous: null });
    expect(book.ledger.cell('Inputs', 1, 1)).toEqual(previous(3));
    book.run();
    expect(book.read('B1', 'Inputs')).toEqual(expected(12));
    book.edit('B1', amount(11));
    expect(at()).toEqual({ state: 'stale', previous: null });
    book.undo();
    expect(at()).toEqual(previous(12));
    book.redo();
    expect(at()).toEqual({ state: 'stale', previous: null });
  } finally {
    book.dispose();
  }
});

test('restoring a row that changes its formula must recheck the previous result', () => {
  const book = sheet(2);
  const first = () => book.ledger.cell('Inputs', 0, 1);
  try {
    book.edit('B1', { type: 'formula', text: 'A1+7' });
    book.run();
    expect(book.read('B1', 'Inputs')).toEqual(expected(8));
    book.undo();
    expect(first()).toEqual({ state: 'stale', previous: null });
    expect(book.ledger.cell('Inputs', 1, 1)).toEqual(previous(3));
    book.run();
    expect(book.read('B1', 'Inputs')).toEqual(expected(2));
    book.redo();
    expect(first()).toEqual({ state: 'stale', previous: null });
    book.run();
    expect(book.read('B1', 'Inputs')).toEqual(expected(8));
  } finally {
    book.dispose();
  }
});
