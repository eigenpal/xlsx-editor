/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// HLOOKUP (ECMA-376 Part 1, 18.17.7.143) in a connected calculation: the family is the function
// map of the engine, injected through its constructor. A cold run computes each formula. A warm
// run after a typed edit recomputes only the formulas whose reads the edit touched: an exact
// search reads the top row up to its first match and one result cell, and an approximate search
// reads the whole top row and one result cell. Each warm result equals a cold run of the same
// workbook.
import { describe, expect, test } from 'bun:test';
import { formatCellRef, parseCellRef, type WorkbookOp } from '@xlsx-editor.dev/core/store';
import { buildXlsx, c, row } from '../../../../../../../scripts/fixtures/builder.ts';
import { capture, open } from '../../../../workbook-source/__tests__/fixtures';
import { GraphBudget } from '../../../../workbook-calculation/budget';
import type { Released } from '../../../../workbook-calculation/committed-ops';
import { ConnectedCalculation } from '../../../../workbook-calculation/connected';
import { DYNAMIC } from '../../../../workbook-calculation/dynamic';
import type { RunScope } from '../../../../workbook-calculation/execute';
import { CapReached } from '../../../engine-limits';
import { entries } from '../index';

const FUNCTIONS = new Map([...DYNAMIC, ...entries()]);

function finish<T>(job: Generator<void, T>) {
  let item = job.next();
  while (!item.done) item = job.next();
  return item.value;
}
const n = (value: number) => ({ kind: 'number' as const, value });
const s = (text: string) => ({ kind: 'string' as const, text });
const at = (address: string) => ({ sheet: 'Inputs', ...parseCellRef(address)! });
const num = (ref: string, value: number): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'Inputs',
  ref,
  value: { type: 'number', value },
});
const text = (ref: string, value: string): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'Inputs',
  ref,
  value: { type: 'string', value },
});
const f = (ref: string, formula: string) => c(ref, 999, { f: formula });

/** Run a proposal to its commit. */
function commit(engine: ConnectedCalculation, frame: unknown, scope: RunScope = {}) {
  const proposal = finish(engine.prepare(frame as never, { ...scope }, new GraphBudget()));
  expect(finish(engine.commit(proposal, new GraphBudget(), () => true))).toBe(true);
}

function book(rows: string, formulas: readonly string[]) {
  const bytes = buildXlsx({ sheets: [{ name: 'Inputs', rows }], calcPr: 'calcMode="manual"' });
  const { store, snapshot } = open(bytes);
  const engine = new ConnectedCalculation(FUNCTIONS);
  const events: Released[] = [];
  store.subscribe((change) =>
    events.push({
      fromRevision: change.fromRevision + 1,
      toRevision: change.toRevision + 1,
      change,
    })
  );
  const sync = (snap = capture(store)) =>
    finish(
      engine.synchronize(
        { revision: store.revision + 1, storeRevision: store.revision, snapshot: snap },
        events.splice(0),
        new GraphBudget()
      )
    );
  let frame = sync(snapshot);
  return {
    engine,
    setup: (scope: RunScope = {}) => finish(engine.prepare(frame, { ...scope }, new GraphBudget())),
    run: (scope: RunScope = {}) => commit(engine, frame, scope),
    read: (address: string) => engine.outcome(at(address)),
    /** Apply typed ops; the formulas that the edit invalidates, sorted. */
    set(...ops: WorkbookOp[]) {
      const result = store.transact(ops);
      if (!result.ok) throw Error(JSON.stringify(result));
      frame = sync();
      return Array.from(frame.invalidated, (id) =>
        formatCellRef(frame.index.formula(id).ref)
      ).sort();
    },
    /** The outcome of each formula in a cold engine over the current workbook. */
    cold() {
      const fresh = new ConnectedCalculation(FUNCTIONS);
      const first = finish(
        fresh.synchronize(
          { revision: store.revision + 1, storeRevision: store.revision, snapshot: capture(store) },
          [],
          new GraphBudget()
        )
      );
      commit(fresh, first);
      return Object.fromEntries(formulas.map((ref) => [ref, fresh.outcome(at(ref))]));
    },
    warm: () => Object.fromEntries(formulas.map((ref) => [ref, engine.outcome(at(ref))])),
  };
}

/**
 * A1:E1 = 1, 3, 5, 7, 9; A2:E2 = 10 to 50; A3:E3 = a to e; A5:C5 = Axles, Bearings, Bolts;
 * A6:C6 = 4, 6, 9; A10 = 5. G1 is an exact search for A10, G2 an approximate search for 6, G3
 * a pattern over texts, and G4 reads G1 as its row number.
 */
const TABLE =
  row(1, [
    c('A1', 1),
    c('B1', 3),
    c('C1', 5),
    c('D1', 7),
    c('E1', 9),
    f('G1', 'HLOOKUP(A10,A1:E3,2,FALSE)'),
  ]) +
  row(2, [
    c('A2', 10),
    c('B2', 20),
    c('C2', 30),
    c('D2', 40),
    c('E2', 50),
    f('G2', 'HLOOKUP(6,A1:E3,3)'),
  ]) +
  row(3, [
    c('A3', 'a'),
    c('B3', 'b'),
    c('C3', 'c'),
    c('D3', 'd'),
    c('E3', 'e'),
    f('G3', 'HLOOKUP("b*",A5:C6,2,FALSE)'),
  ]) +
  row(4, [f('G4', 'HLOOKUP(1,A1:E3,G1/10-1)')]) +
  row(5, [c('A5', 'Axles'), c('B5', 'Bearings'), c('C5', 'Bolts')]) +
  row(6, [c('A6', 4), c('B6', 6), c('C6', 9)]) +
  row(10, [c('A10', 5)]);
const FORMULAS = ['G1', 'G2', 'G3', 'G4'];

describe('HLOOKUP in a connected calculation', () => {
  test('a cold run computes each search', () => {
    const b = book(TABLE, FORMULAS);
    b.run();
    expect(b.warm()).toEqual({ G1: n(30), G2: s('c'), G3: n(6), G4: n(10) });
    expect(b.cold()).toEqual(b.warm());
  });

  test('an exact search follows edits of its keys up to the match and its result cell', () => {
    const b = book(TABLE, FORMULAS);
    b.run();
    // A cell of the table that the search did not read: no formula changes.
    expect(b.set(num('D2', 41))).toEqual([]);
    // A key after the match: only the approximate searches read it.
    expect(b.set(num('E1', 11))).toEqual(['G2', 'G4']);
    b.run();
    expect(b.read('G1')).toEqual(n(30));
    // The result cell of G1.
    expect(b.set(num('C2', 31))).toEqual(['G1', 'G4']);
    b.run();
    expect(b.read('G1')).toEqual(n(31));
    // G4 reads row INT(3.1 - 1) = 2 of column A.
    expect(b.read('G4')).toEqual(n(10));
    expect(b.warm()).toEqual(b.cold());
    // A key before the match that now matches: the search stops earlier. The equal keys
    // leave the approximate searches out of order.
    expect(b.set(num('B1', 5))).toEqual(['G1', 'G2', 'G4']);
    b.run();
    expect(b.read('G1')).toEqual(n(20));
    expect(b.read('G2')).toEqual({ kind: 'unsupported', reason: 'unsorted-lookup' });
    expect(b.set(num('C2', 32))).toEqual([]);
    expect(b.set(num('B2', 21))).toEqual(['G1', 'G4']);
    b.run();
    expect(b.read('G1')).toEqual(n(21));
    expect(b.warm()).toEqual(b.cold());
  });

  test('a new lookup value moves the reads to another column', () => {
    const b = book(TABLE, FORMULAS);
    b.run();
    expect(b.set(num('A10', 7))).toEqual(['G1', 'G4']);
    b.run();
    expect(b.read('G1')).toEqual(n(40));
    expect(b.set(num('C2', 31))).toEqual([]);
    expect(b.set(num('D2', 42))).toEqual(['G1', 'G4']);
    b.run();
    expect(b.read('G1')).toEqual(n(42));
    // No match: #N/A, and the whole top row is read.
    expect(b.set(num('A10', 8))).toEqual(['G1', 'G4']);
    b.run();
    expect(b.read('G1')).toEqual({ kind: 'error', code: '#N/A' });
    expect(b.read('G4')).toEqual({ kind: 'error', code: '#N/A' });
    expect(b.set(num('E1', 8))).toEqual(['G1', 'G2', 'G4']);
    b.run();
    expect(b.read('G1')).toEqual(n(50));
    expect(b.warm()).toEqual(b.cold());
  });

  test('an approximate search follows every key and its result cell', () => {
    const b = book(TABLE, FORMULAS);
    b.run();
    expect(b.set(num('A1', 0))).toEqual(['G1', 'G2', 'G4']);
    b.run();
    expect(b.read('G2')).toEqual(s('c'));
    // Keys out of order: refused, never guessed.
    expect(b.set(num('D1', 2))).toEqual(['G2', 'G4']);
    b.run();
    expect(b.read('G2')).toEqual({ kind: 'unsupported', reason: 'unsorted-lookup' });
    expect(b.set(num('D1', 7))).toEqual(['G2', 'G4']);
    b.run();
    expect(b.read('G2')).toEqual(s('c'));
    expect(b.set(text('C3', 'see'))).toEqual(['G2']);
    b.run();
    expect(b.read('G2')).toEqual(s('see'));
    expect(b.warm()).toEqual(b.cold());
  });

  test('a pattern over texts follows typed text edits', () => {
    const b = book(TABLE, FORMULAS);
    b.run();
    expect(b.set(text('A5', 'Bars'))).toEqual(['G3']);
    b.run();
    expect(b.read('G3')).toEqual(n(4));
    // The search stopped at A5: later texts are not read.
    expect(b.set(text('C5', 'Brakes'))).toEqual([]);
    expect(b.set(text('A5', 'Axles'))).toEqual(['G3']);
    b.run();
    expect(b.read('G3')).toEqual(n(6));
    expect(b.warm()).toEqual(b.cold());
  });

  test('a formula in the top row is calculated before the search', () => {
    const b = book(
      row(1, [c('A1', 1), f('B1', '1+2'), c('C1', 5), f('D1', 'HLOOKUP(3,A1:C2,2,FALSE)')]) +
        row(2, [c('A2', 10), c('B2', 20), c('C2', 30)]),
      ['B1', 'D1']
    );
    b.run();
    expect(b.read('D1')).toEqual(n(20));
    expect(b.cold()).toEqual(b.warm());
  });

  test('a run past its step cap stops with no proof', () => {
    const b = book(TABLE, FORMULAS);
    expect(() => b.setup({ limits: { maxRunSteps: 5 } })).toThrow(CapReached);
    expect(b.read('G1')).toBeUndefined();
    b.run();
    expect(b.read('G1')).toEqual(n(30));
  });
});
