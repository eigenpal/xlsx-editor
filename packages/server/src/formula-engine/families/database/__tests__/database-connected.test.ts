/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The database family through a connected calculation: a synthetic workbook, the family as the
// functions of the run scope, an edit of a record, cancellation, and the step cap. The data is
// the database grid of 18.17.7.77 in five records; each expected value is counted by hand.
import { describe, expect, test } from 'bun:test';
import type { WorkbookOp } from '@xlsx-editor.dev/core/store';
import { buildXlsx, c, row } from '../../../../../../../scripts/fixtures/builder.ts';
import { capture, open } from '../../../../workbook-source/__tests__/fixtures';
import { GraphBudget, GraphStopped } from '../../../../workbook-calculation/budget';
import type { Released } from '../../../../workbook-calculation/committed-ops';
import { ConnectedCalculation } from '../../../../workbook-calculation/connected';
import type { RunScope } from '../../../../workbook-calculation/execute';
import { CapReached } from '../../../engine-limits';
import { testFunctions } from './database-eval';

function finish<T>(job: Generator<void, T>) {
  let item = job.next();
  while (!item.done) item = job.next();
  return item.value;
}

const ROWS =
  row(1, [
    c('A1', 'Tree'),
    c('B1', 'Height'),
    c('C1', 'Age'),
    c('D1', 'Yield'),
    c('F1', 'Tree'),
    c('G1', 'Height'),
    c('H1', 999, { f: 'DSUM(A1:D6,"Yield",F1:F2)' }),
  ]) +
  row(2, [
    c('A2', 'Apple'),
    c('B2', 18),
    c('C2', 20),
    c('D2', 14),
    c('F2', 'Apple'),
    c('G2', '>13'),
    c('H2', 999, { f: 'DGET(A1:D6,"Yield",F1:G2)' }),
  ]) +
  row(3, [
    c('A3', 'Pear'),
    c('B3', 12),
    c('C3', 12),
    c('D3', 10),
    c('H3', 999, { f: 'DCOUNT(A1:D6,"Yield",F1:F2)+COUNTIF(A2:A6,"Pear")' }),
  ]) +
  row(4, [c('A4', 'Cherry'), c('B4', 13), c('C4', 14), c('D4', 9)]) +
  row(5, [c('A5', 'Apple'), c('B5', 10), c('C5', 15), c('D5', 10)]) +
  row(6, [c('A6', 'Pear'), c('B6', 9), c('C6', 8), c('D6', 8)]);

function book() {
  const { store, snapshot } = open(
    buildXlsx({ sheets: [{ name: 'Inputs', rows: ROWS }], calcPr: 'calcMode="manual"' })
  );
  const engine = new ConnectedCalculation(testFunctions());
  const events: Released[] = [];
  store.subscribe((change) =>
    events.push({
      fromRevision: change.fromRevision + 1,
      toRevision: change.toRevision + 1,
      change,
    })
  );
  const sync = (s = capture(store)) =>
    finish(
      engine.synchronize(
        { revision: store.revision + 1, storeRevision: store.revision, snapshot: s },
        events.splice(0),
        new GraphBudget()
      )
    );
  let frame = sync(snapshot);
  const scope: RunScope = { full: true };
  return {
    setup: (more: Partial<RunScope> = {}, budget = new GraphBudget()) =>
      finish(engine.prepare(frame, { ...scope, ...more }, budget)),
    run() {
      const proposal = finish(engine.prepare(frame, scope, new GraphBudget()));
      expect(finish(engine.commit(proposal, new GraphBudget(), () => true))).toBe(true);
    },
    read: (ref: string) => {
      const [, col, r] = /^([A-Z])(\d+)$/.exec(ref)!;
      return engine.outcome({ sheet: 'Inputs', row: Number(r) - 1, col: col!.charCodeAt(0) - 65 });
    },
    set(op: WorkbookOp) {
      const result = store.transact([op]);
      if (!result.ok) throw Error(JSON.stringify(result));
      frame = sync();
    },
  };
}

const n = (value: number) => ({ kind: 'number' as const, value });

describe('a connected calculation', () => {
  test('calculates, and recalculates after an edit of a record', () => {
    const b = book();
    b.run();
    expect([b.read('H1'), b.read('H2'), b.read('H3')]).toEqual([n(24), n(14), n(4)]);
    // Apple at row 5 now yields 20: DSUM 14 + 20.
    b.set({ op: 'setCellValue', sheet: 'Inputs', ref: 'D5', value: { type: 'number', value: 20 } });
    b.run();
    expect([b.read('H1'), b.read('H2'), b.read('H3')]).toEqual([n(34), n(14), n(4)]);
    // A second match gives #NUM! under ECMA-376 Part 1, 18.17.7.90.
    b.set({ op: 'setCellValue', sheet: 'Inputs', ref: 'B5', value: { type: 'number', value: 15 } });
    b.run();
    expect(b.read('H2')).toEqual({
      kind: 'error',
      code: '#NUM!',
    });
  });

  test('a cancelled run publishes nothing', () => {
    const b = book();
    const controller = new AbortController();
    controller.abort();
    expect(() => b.setup({}, new GraphBudget({}, controller.signal))).toThrow(GraphStopped);
    expect(b.read('H1')).toBeUndefined();
  });

  test('a run past the step cap stops with the cap', () => {
    const b = book();
    expect(() => b.setup({ limits: { maxRunSteps: 20 } })).toThrow(CapReached);
    expect(b.read('H1')).toBeUndefined();
  });
});
