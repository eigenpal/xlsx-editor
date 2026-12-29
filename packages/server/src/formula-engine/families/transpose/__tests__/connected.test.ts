/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// TRANSPOSE (ECMA-376 Part 1, 18.17.7.327) in a connected calculation: the family is the function
// map of the engine, injected through its constructor. The array of TRANSPOSE reaches SUM
// (18.17.7.306) and INDEX (18.17.7.166) in single-cell formulas, and a typed edit of a source
// cell recalculates each reader and the formulas downstream of it. Each warm result equals a
// cold run of the same workbook. An array formula and a direct call place no spill: the run
// keeps its explicit refusals.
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
const s = (text: string) => ({ kind: 'string' as const, text });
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
 * A1:C2 = 1, 2, 3 / 4, 5, 6. E1 sums the transpose, E2 and E3 read two of its items, and E4
 * reads E2. G1 calls TRANSPOSE where one value is expected. A9 is outside the source.
 */
const TABLE =
  row(1, [
    c('A1', 1),
    c('B1', 2),
    c('C1', 3),
    f('E1', 'SUM(TRANSPOSE(A1:C2))'),
    f('G1', 'TRANSPOSE(A1:C2)'),
  ]) +
  row(2, [c('A2', 4), c('B2', 5), c('C2', 6), f('E2', 'INDEX(TRANSPOSE(A1:C2),3,2)')]) +
  row(3, [f('E3', 'INDEX(TRANSPOSE(A1:C2),1,2)')]) +
  row(4, [f('E4', 'E2*10')]) +
  row(9, [c('A9', 7)]);
const FORMULAS = ['E1', 'E2', 'E3', 'E4', 'G1'];
const NOT = unsupported('function-not-calculated', 'TRANSPOSE');

describe('TRANSPOSE in a connected calculation', () => {
  test('a cold run gives the array to SUM and INDEX, and refuses the direct call', () => {
    const b = book(TABLE, FORMULAS);
    b.run();
    expect(b.warm()).toEqual({ E1: n(21), E2: n(6), E3: n(4), E4: n(60), G1: NOT });
    expect(b.cold()).toEqual(b.warm());
  });

  test('typed edits of the source recalculate each reader and its dependents', () => {
    const b = book(TABLE, FORMULAS);
    b.run();
    // Outside the source: nothing changes.
    expect(b.set(num('A9', 8))).toEqual([]);
    // The direct call reads no cell, but its formula text names the source, so the graph
    // schedules it again; it gives the same refusal.
    expect(b.set(num('C2', 60))).toEqual(['E1', 'E2', 'E3', 'E4', 'G1']);
    b.run();
    expect(b.warm()).toEqual({ E1: n(75), E2: n(60), E3: n(4), E4: n(600), G1: NOT });
    expect(b.set(num('A2', 40))).toEqual(['E1', 'E2', 'E3', 'E4', 'G1']);
    b.run();
    expect(b.read('E3')).toEqual(n(40));
    expect(b.read('E1')).toEqual(n(111));
    expect(b.warm()).toEqual(b.cold());
  });

  test('text, cleared cells and errors keep their transposed places', () => {
    const b = book(TABLE, FORMULAS);
    b.run();
    // SUM reads numbers only from an array; INDEX gives the text.
    expect(b.set(text('C2', 'six'))).toEqual(['E1', 'E2', 'E3', 'E4', 'G1']);
    b.run();
    expect(b.read('E1')).toEqual(n(15));
    expect(b.read('E2')).toEqual(s('six'));
    // The text "six" is no number for the operator downstream.
    expect(b.read('E4')).toEqual(err('#VALUE!'));
    // A cleared cell has no stated value in the array: no reader keeps an earlier result.
    expect(b.set(clear('C2'))).toEqual(['E1', 'E2', 'E3', 'E4', 'G1']);
    b.run();
    expect(b.read('E1')).toEqual(NOT);
    expect(b.read('E2')).toEqual(NOT);
    expect(b.read('E4')).toMatchObject({ kind: 'unsupported' });
    expect(b.warm()).toEqual(b.cold());
    // The walk stopped at C2, and a value there makes the array whole again.
    expect(b.set(num('C2', 7))).toEqual(['E1', 'E2', 'E3', 'E4', 'G1']);
    b.run();
    expect(b.read('E1')).toEqual(n(22));
    expect(b.read('E4')).toEqual(n(70));
    expect(b.warm()).toEqual(b.cold());
  });

  test('a calculated error and a stored error reach SUM in transposed order', () => {
    const b = book(
      row(1, [
        c('A1', 1),
        f('B1', '1/0'),
        f('E1', 'SUM(TRANSPOSE(A1:B2))'),
        f('F1', 'SUM(A1:B2)'),
      ]) +
        row(2, [
          // A stored error value (`ST_CellType` `e`, 18.18.11).
          '<c r="A2" t="e"><v>#NUM!</v></c>',
          c('B2', 4),
          f('E2', 'INDEX(TRANSPOSE(A1:B2),2,1)'),
        ]),
      ['B1', 'E1', 'F1', 'E2']
    );
    b.run();
    expect(b.read('F1')).toEqual(err('#DIV/0!'));
    expect(b.read('E1')).toEqual(err('#NUM!'));
    expect(b.read('E2')).toEqual(err('#DIV/0!'));
    expect(b.set(num('B2', 5))).toEqual(['E1', 'E2', 'F1']);
    b.run();
    expect(b.warm()).toEqual(b.cold());
  });

  test('an array formula and a direct call place no spill', () => {
    const b = book(
      row(1, [
        c('A1', 1),
        c('B1', 2),
        // An array formula over D1:D2 (18.3.1.40, `ST_CellFormulaType` `array`, 18.18.6).
        '<c r="D1"><f t="array" ref="D1:D2">TRANSPOSE(A1:B1)</f><v>1</v></c>',
        f('F1', 'TRANSPOSE(A1:B1)'),
        f('G1', 'SUM(TRANSPOSE(A1:B1))'),
      ]) + row(2, ['<c r="D2"><v>2</v></c>']),
      ['D1', 'F1', 'G1']
    );
    b.run();
    expect(b.read('D1')).toEqual(unsupported('outside-subset', 'array-formula'));
    expect(b.read('F1')).toEqual(NOT);
    expect(b.read('G1')).toEqual(n(3));
    // The stored value of the second cell of the array formula stays as it is.
    expect(b.read('D2')).toBeUndefined();
    expect(b.set(num('B1', 3))).toContain('G1');
    b.run();
    expect(b.read('G1')).toEqual(n(4));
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
