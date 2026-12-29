/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The asset depreciation family in a connected run: a workbook built in memory, the function map
// of the run with the family and the dynamic references, a warm run after an edit, a rebuild,
// the date system, an open call, cancellation and the run step cap.
import { describe, expect, test } from 'bun:test';
import { formatCellRef, parseCellRef, type WorkbookOp } from '@xlsx-editor.dev/core/store';
import { buildXlsx, c, row } from '../../../../../../../scripts/fixtures/builder.ts';
import { GraphBudget, GraphStopped } from '../../../../workbook-calculation/budget';
import type { Released } from '../../../../workbook-calculation/committed-ops';
import { ConnectedCalculation } from '../../../../workbook-calculation/connected';
import { DYNAMIC } from '../../../../workbook-calculation/dynamic';
import type { RunScope } from '../../../../workbook-calculation/execute';
import { capture, open } from '../../../../workbook-source/__tests__/fixtures';
import { CapReached } from '../../../engine-limits';
import { entries } from '../index';

/** The function map of a run: the caller gives the date system of the workbook. */
const functions = (date1904 = false) => new Map([...DYNAMIC, ...entries({ date1904 })]);

function finish<T>(job: Generator<void, T>) {
  let item = job.next();
  while (!item.done) item = job.next();
  return item.value;
}
const at = (address: string) => ({ sheet: 'Inputs', ...parseCellRef(address)! });
const f = (ref: string, text: string) => c(ref, 999, { f: text });
const edit = (ref: string, value: number): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'Inputs',
  ref,
  value: { type: 'number', value },
});

function book(rows: string, date1904 = false, enabled = true) {
  const { store, snapshot } = open(
    buildXlsx({ sheets: [{ name: 'Inputs', rows }], calcPr: 'calcMode="manual"', date1904 })
  );
  const engine = new ConnectedCalculation(enabled ? functions(date1904) : undefined);
  const events: Released[] = [];
  store.subscribe((change) =>
    events.push({
      fromRevision: change.fromRevision + 1,
      toRevision: change.toRevision + 1,
      change,
    })
  );
  const sync = (s = capture(store), rebuild = false) =>
    finish(
      engine.synchronize(
        { revision: store.revision + 1, storeRevision: store.revision, snapshot: s },
        events.splice(0),
        new GraphBudget(),
        rebuild
      )
    );
  let frame = sync(snapshot);
  const scope: RunScope = {};
  const refs = (ids: Iterable<number>) =>
    Array.from(ids, (id) => formatCellRef(frame.index.formula(id).ref)).sort();
  return {
    scope,
    /** Run, commit, and give the cells that the run calculated. */
    run(runScope: RunScope = scope, budget = new GraphBudget()) {
      const proposal = finish(engine.prepare(frame, runScope, budget));
      const calculated = refs(proposal.results.keys());
      expect(finish(engine.commit(proposal, new GraphBudget(), () => true))).toBe(true);
      return calculated;
    },
    read: (address: string) => engine.outcome(at(address)),
    /** Edit a cell, and give the formula cells that the edit invalidated. */
    set(op: WorkbookOp) {
      const result = store.transact([op]);
      if (!result.ok) throw Error(JSON.stringify(result));
      frame = sync();
      return refs(frame.invalidated);
    },
    rebuild() {
      frame = sync(capture(store), true);
    },
  };
}

const n = (value: number) => ({ kind: 'number' as const, value });

// A1 and B1 are 2008-08-19 and 2008-12-31 in the 1900 system; C1 is the cost, D1 the period.
// The cells of the row go in column order.
const ROWS = row(1, [
  c('A1', 39679),
  c('B1', 39813),
  c('C1', 2400),
  c('D1', 1),
  f('E1', 'AMORLINC(C1,A1,B1,300,D1,0.15,1)'),
  f('F1', 'AMORDEGRC(C1,A1,B1,300,D1,0.15,1)'),
  f('G1', 'AMORDEGRC(C1,INDIRECT("A1"),B1,300,D1+3,0.15,1)'),
  c('H1', 5),
  f('I1', 'SUM(E1:F1)'),
]);

describe('connected asset depreciation calls', () => {
  test('results, a warm run after an edit, and a rebuild', () => {
    const s = book(ROWS);
    expect(s.run()).toEqual(['E1', 'F1', 'G1', 'I1']);
    expect(s.read('E1')).toEqual(n(360));
    expect(s.read('F1')).toEqual(n(776));
    // Period 4 of a life of 6.67 years can be the period before the last: open.
    expect(s.read('G1')).toEqual({
      kind: 'unsupported',
      reason: 'function-not-calculated',
      subject: 'AMORDEGRC',
    });
    expect(s.read('I1')).toEqual(n(1136));

    // A cell that no formula names: nothing is invalidated. The warm run keeps the proofs of E1,
    // F1 and I1, and calculates only G1 again, which reads a dynamic reference.
    expect(s.set(edit('H1', 6))).toEqual([]);
    expect(s.run()).toEqual(['G1']);
    expect(s.read('F1')).toEqual(n(776));

    // The cost doubles: 720 a year; 1800 x 134 / 365 = 660.82 rounds to 661, then
    // 4139 x 0.375 = 1552.125 rounds to 1552.
    expect(s.set(edit('C1', 4800))).toEqual(['E1', 'F1', 'G1', 'I1']);
    expect(s.read('E1')).toBeUndefined();
    expect(s.run()).toEqual(['E1', 'F1', 'G1', 'I1']);
    expect(s.read('E1')).toEqual(n(720));
    expect(s.read('F1')).toEqual(n(1552));
    expect(s.read('I1')).toEqual(n(2272));

    // Period 0: 720 x 134 / 365 and 661. G1 is period 3: 4800 - 661 - 1552 - 970 = 1617 left,
    // and 1617 x 0.375 = 606.375 rounds to 606.
    s.set(edit('D1', 0));
    s.run();
    expect((s.read('E1') as { value: number }).value).toBeCloseTo((720 * 134) / 365, 10);
    expect(s.read('F1')).toEqual(n(661));
    expect(s.read('G1')).toEqual(n(606));

    // A rebuild drops every proof, and the next run gives the same values again.
    s.rebuild();
    expect(s.read('F1')).toBeUndefined();
    expect(s.run()).toEqual(['E1', 'F1', 'G1', 'I1']);
    expect(s.read('F1')).toEqual(n(661));
    expect(s.read('G1')).toEqual(n(606));
  });

  test('the family of the workbook date system reads its serial days', () => {
    // The same dates in the 1904 system.
    const rows = row(1, [
      c('A1', 39679 - 1462),
      c('B1', 39813 - 1462),
      f('C1', 'AMORLINC(2400,A1,B1,300,1,0.15,1)'),
      f('D1', 'AMORDEGRC(2400,A1,B1,300,1,0.15,1)'),
      f('E1', 'AMORLINC(2400,A1,2958465,300,1,0.15,1)'),
    ]);
    const s = book(rows, true);
    s.run();
    expect(s.read('C1')).toEqual(n(360));
    expect(s.read('D1')).toEqual(n(776));
    // 2958465 is past the last day of the 1904 system.
    expect(s.read('E1')).toEqual({ kind: 'error', code: '#NUM!' });
  });

  test('without the family, the run does not calculate the names', () => {
    const s = book(row(1, [f('A1', 'AMORLINC(2400,39679,39813,300,1,0.15,1)')]), false, false);
    s.run({});
    expect(s.read('A1')).toMatchObject({ reason: 'function-not-calculated', subject: 'AMORLINC' });
  });

  test('a cancelled run and a capped run publish no result', () => {
    const s = book(row(1, [f('A1', 'AMORDEGRC(1E9,39679,39813,0,900,0.0001,1)')]));
    const stop = (job: () => unknown) => {
      try {
        job();
      } catch (error) {
        return error;
      }
      return undefined;
    };
    const controller = new AbortController();
    controller.abort();
    const cancelled = stop(() => s.run(s.scope, new GraphBudget({}, controller.signal)));
    expect(cancelled).toBeInstanceOf(GraphStopped);
    expect((cancelled as GraphStopped).reason).toBe('cancelled');
    expect(s.read('A1')).toBeUndefined();
    // 901 periods of steps pass a cap of 100 steps.
    const capped = stop(() => s.run({ ...s.scope, limits: { maxRunSteps: 100 } }));
    expect(capped).toBeInstanceOf(CapReached);
    expect((capped as CapReached).cap).toBe('run-steps');
    expect(s.read('A1')).toBeUndefined();
    s.run();
    expect(s.read('A1')).toMatchObject({ kind: 'number' });
  });
});
