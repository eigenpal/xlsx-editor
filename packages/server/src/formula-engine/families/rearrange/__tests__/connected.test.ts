/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The rearrange family in a connected calculation: the map is the function map of the engine,
// injected through its constructor, with an explicit profile of these entries only. The arrays
// reach SUM (18.17.7.306) and INDEX (18.17.7.166) in single-cell formulas. A typed edit of a
// source cell recalculates each reader, and each warm result equals a cold run. A direct call
// is refused and places no spill.
import { describe, expect, test } from 'bun:test';
import { formatCellRef, parseCellRef, type WorkbookOp } from '@xlsx-editor.dev/core/store';
import { buildXlsx, c, row } from '../../../../../../../scripts/fixtures/builder.ts';
import { errorValue, unsupported, type FormulaError } from '../../../../formula/formula-values';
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
const err = (code: FormulaError) => errorValue(code);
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
const clear = (ref: string): WorkbookOp => ({ op: 'clearValues', sheet: 'Inputs', ref });
const f = (ref: string, formula: string) => c(ref, 999, { f: formula });

/** Run a proposal of `engine` over `frame` to its commit. */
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
  const outcomes = (e: ConnectedCalculation) =>
    Object.fromEntries(formulas.map((ref) => [ref, e.outcome(at(ref))]));
  return {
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
 * A1:C3 = 1 to 9, row by row. E1 sums the first two rows, E2 reads one item of two chosen
 * columns, E3 sums a SEQUENCE sized by A1, E4 reads E2, and G1 calls TAKE directly.
 */
const TABLE =
  row(1, [
    c('A1', 1),
    c('B1', 2),
    c('C1', 3),
    f('E1', 'SUM(TAKE(A1:C3,2))'),
    f('G1', 'TAKE(A1:C3,1)'),
  ]) +
  row(2, [c('A2', 4), c('B2', 5), c('C2', 6), f('E2', 'INDEX(CHOOSECOLS(A1:C3,3,1),3,1)')]) +
  row(3, [c('A3', 7), c('B3', 8), c('C3', 9), f('E3', 'SUM(SEQUENCE(A1,1,B1))')]) +
  row(4, [f('E4', 'E2*2')]) +
  row(5, [f('E5', 'SUM(VSTACK(A1:C1,A3:C3))')]);
const FORMULAS = ['E1', 'E2', 'E3', 'E4', 'E5', 'G1'];

describe('the rearrange family in a connected calculation', () => {
  test('a cold run gives each array to SUM and INDEX, and refuses the direct call', () => {
    const b = book(TABLE, FORMULAS);
    b.run();
    expect(b.warm()).toEqual({
      E1: n(21),
      E2: n(9),
      E3: n(2),
      E4: n(18),
      E5: n(30),
      G1: unsupported('function-not-calculated', 'TAKE'),
    });
    expect(b.cold()).toEqual(b.warm());
  });

  test('typed edits recalculate the readers and their dependents', () => {
    const b = book(TABLE, FORMULAS);
    b.run();
    // TAKE reads only the first two rows. Its refused scalar form reads no cells.
    expect(b.set(num('C3', 90))).toEqual(['E2', 'E4', 'E5']);
    b.run();
    expect(b.read('E2')).toEqual(n(90));
    expect(b.read('E4')).toEqual(n(180));
    expect(b.read('E5')).toEqual(n(111));
    expect(b.read('E1')).toEqual(n(21));
    // A1 sizes the SEQUENCE of E3: 3 items from B1 = 2.
    expect(b.set(num('A1', 3))).toContain('E3');
    b.run();
    expect(b.read('E3')).toEqual(n(2 + 3 + 4));
    // A text size stops E3 with #VALUE! (design D3); a cleared size of 0 is refused.
    expect(b.set(text('A1', 'x'))).toContain('E3');
    b.run();
    expect(b.read('E3')).toEqual(err('#VALUE!'));
    expect(b.set(clear('A1'))).toContain('E3');
    b.run();
    expect(b.read('E3')).toEqual(unsupported('function-not-calculated', 'SEQUENCE'));
    expect(b.warm()).toEqual(b.cold());
  });

  test('a run past its step cap stops with no proof', () => {
    const b = book(TABLE, FORMULAS);
    expect(() => b.setup({ limits: { maxRunSteps: 20 } })).toThrow(CapReached);
    expect(b.read('E1')).toBeUndefined();
    b.run();
    expect(b.read('E1')).toEqual(n(21));
  });
});
