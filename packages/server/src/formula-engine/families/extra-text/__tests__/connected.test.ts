/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The extra text family in a connected calculation: the family is part of the function map of
// the engine, injected through its constructor, as an explicit profile would inject it. Stored
// formulas keep the `_xlfn.` prefix. A typed edit of a source cell recalculates each reader, and
// each warm result equals a cold run. A direct TEXTSPLIT call places no spill.
import { describe, expect, test } from 'bun:test';
import { formatCellRef, parseCellRef, type WorkbookOp } from '@xlsx-editor.dev/core/store';
import { buildXlsx, c, row } from '../../../../../../../scripts/fixtures/builder.ts';
import { unsupported } from '../../../../formula/formula-values';
import { capture, open } from '../../../../workbook-source/__tests__/fixtures';
import { GraphBudget } from '../../../../workbook-calculation/budget';
import type { Released } from '../../../../workbook-calculation/committed-ops';
import { ConnectedCalculation } from '../../../../workbook-calculation/connected';
import { DYNAMIC } from '../../../../workbook-calculation/dynamic';
import { entries } from '../index';

const FUNCTIONS = new Map([...DYNAMIC, ...entries()]);

function finish<T>(job: Generator<void, T>) {
  let item = job.next();
  while (!item.done) item = job.next();
  return item.value;
}
const s = (text: string) => ({ kind: 'string' as const, text });
const at = (address: string) => ({ sheet: 'Inputs', ...parseCellRef(address)! });
const text = (ref: string, value: string): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'Inputs',
  ref,
  value: { type: 'string', value },
});
const clear = (ref: string): WorkbookOp => ({ op: 'clearValues', sheet: 'Inputs', ref });
const f = (ref: string, formula: string) => c(ref, 999, { f: formula });

/** Run a proposal of `engine` over `frame` to its commit. */
function commit(engine: ConnectedCalculation, frame: unknown) {
  const proposal = finish(engine.prepare(frame as never, {}, new GraphBudget()));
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
  const outcomes = (e: ConnectedCalculation) =>
    Object.fromEntries(formulas.map((ref) => [ref, e.outcome(at(ref))]));
  return {
    run: () => commit(engine, frame),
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
    warm: () => outcomes(engine),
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
      return outcomes(fresh);
    },
  };
}

/**
 * A1:C1 = "a", "b", "c". A2 = "x-y;z". E1 joins A1:C1, E2 reads one item of a split of A2, F2
 * takes the text after the first "-", E3 calls TEXTSPLIT where one value is expected, and E4
 * reads E1. A9 is outside each source.
 */
const TABLE =
  row(1, [c('A1', 'a'), c('B1', 'b'), c('C1', 'c'), f('E1', '_xlfn.TEXTJOIN("-",FALSE,A1:C1)')]) +
  row(2, [
    c('A2', 'x-y;z'),
    f('E2', 'INDEX(_xlfn.TEXTSPLIT(A2,"-",";"),2,1)'),
    f('F2', '_xlfn.TEXTAFTER(A2,"-")'),
  ]) +
  row(3, [f('E3', '_xlfn.TEXTSPLIT(A2,"-")')]) +
  row(4, [f('E4', '_xlfn.CONCAT(E1,"!")')]) +
  row(9, [c('A9', 'q')]);
const FORMULAS = ['E1', 'E2', 'E3', 'E4', 'F2'];
const NOT = unsupported('function-not-calculated', 'TEXTSPLIT');

describe('the extra text family in a connected calculation', () => {
  test('a cold run calculates the stored names, and refuses the direct split', () => {
    const b = book(TABLE, FORMULAS);
    b.run();
    expect(b.warm()).toEqual({
      E1: s('a-b-c'),
      E2: s('z'),
      E3: NOT,
      E4: s('a-b-c!'),
      F2: s('y;z'),
    });
    expect(b.cold()).toEqual(b.warm());
  });

  test('typed edits of a source recalculate each reader and its dependents', () => {
    const b = book(TABLE, FORMULAS);
    b.run();
    expect(b.set(text('A9', 'r'))).toEqual([]);
    expect(b.set(text('B1', 'B'))).toEqual(['E1', 'E4']);
    b.run();
    expect(b.read('E4')).toEqual(s('a-B-c!'));
    // A cleared cell is an empty item of TEXTJOIN with ignore_empty FALSE.
    expect(b.set(clear('B1'))).toEqual(['E1', 'E4']);
    b.run();
    expect(b.read('E1')).toEqual(s('a--c'));
    expect(b.set(text('A2', 'p;q-r'))).toEqual(['E2', 'E3', 'F2']);
    b.run();
    expect(b.read('E2')).toEqual(s('q'));
    expect(b.read('F2')).toEqual(s('r'));
    expect(b.read('E3')).toEqual(NOT);
    expect(b.warm()).toEqual(b.cold());
  });

  test('a split with no second row gives #REF! from INDEX, as a cold run does', () => {
    const b = book(TABLE, FORMULAS);
    b.run();
    expect(b.set(text('A2', 'solo'))).toEqual(['E2', 'E3', 'F2']);
    b.run();
    expect(b.read('E2')).toEqual({ kind: 'error', code: '#REF!' });
    expect(b.read('F2')).toEqual({ kind: 'error', code: '#N/A' });
    expect(b.warm()).toEqual(b.cold());
  });
});
