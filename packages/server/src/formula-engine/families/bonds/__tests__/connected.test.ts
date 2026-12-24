/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The bond family in a connected run: a workbook built in memory, the function map of the run with
// the family and the dynamic references, edits, invalidation, the date system, cancellation and caps.
import { describe, expect, test } from 'bun:test';
import { parseCellRef, type WorkbookOp } from '@xlsx-editor.dev/core/store';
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
  const sync = (s = capture(store)) =>
    finish(
      engine.synchronize(
        { revision: store.revision + 1, storeRevision: store.revision, snapshot: s },
        events.splice(0),
        new GraphBudget()
      )
    );
  let frame = sync(snapshot);
  const scope: RunScope = {};
  return {
    scope,
    run(runScope: RunScope = scope, budget = new GraphBudget()) {
      const proposal = finish(engine.prepare(frame, runScope, budget));
      expect(finish(engine.commit(proposal, new GraphBudget(), () => true))).toBe(true);
      return proposal;
    },
    read: (address: string) => engine.outcome(at(address)),
    set(op: WorkbookOp) {
      const result = store.transact([op]);
      if (!result.ok) throw Error(JSON.stringify(result));
      frame = sync();
      return [...frame.invalidated].map((id) => frame.index.formula(id).ref.col);
    },
  };
}

const n = (value: number) => ({ kind: 'number' as const, value });
const near = (outcome: unknown, expected: number, digits: number) => {
  expect(outcome).toMatchObject({ kind: 'number' });
  expect((outcome as { value: number }).value).toBeCloseTo(expected, digits);
};

describe('connected bond calls', () => {
  test('results, a dynamic reference, and a recalculation after an edit', () => {
    // A1 is 2008-02-15 and B1 is 2017-11-15 in the 1900 date system.
    const s = book(
      row(1, [
        c('A1', 39493),
        c('B1', 43054),
        f('C1', 'PRICE(A1,B1,0.0575,0.065,100,2,0)'),
        f('D1', 'COUPNUM(INDIRECT("A1"),B1,2)'),
        f('E1', 'YIELD(A1,B1,0.0575,C1,100,2,0)'),
        f('F1', 'TBILLPRICE(A1,A1+62,0.09)'),
        f('G1', 'AMORLINC(2400,A1,B1,300,1,0.15,1)'),
      ])
    );
    s.run();
    near(s.read('C1'), 94.6344, 4);
    expect(s.read('D1')).toEqual(n(20));
    near(s.read('E1'), 0.065, 9);
    near(s.read('F1'), 98.45, 9);
    expect(s.read('G1')).toEqual({
      kind: 'unsupported',
      reason: 'function-not-calculated',
      subject: 'AMORLINC',
    });
    // B1 is now 2008-05-15: one coupon is left. C1 to E1 and G1 (columns 2, 3, 4 and 6) name B1;
    // F1 does not.
    expect(s.set(edit('B1', 39583)).sort()).toEqual([2, 3, 4, 6]);
    expect(s.read('C1')).toBeUndefined();
    s.run();
    expect(s.read('D1')).toEqual(n(1));
    // With one coupon left, YIELD takes the closed form of 18.17.7.353: A = 90, E = 180 and
    // DSR = 90 days by the 30/360 basis.
    const price = (s.read('C1') as { value: number }).value;
    const paid = price / 100 + (0.5 * 0.0575) / 2;
    near(s.read('E1'), ((1 + 0.0575 / 2 - paid) / paid) * ((2 * 180) / 90), 12);
  });

  test('the family of the workbook date system gives its serial days', () => {
    // 2007-01-25 and 2008-11-15 are 37645 and 38305 in the 1904 date system.
    const s = book(row(1, [c('A1', 37645), c('B1', 38305), f('C1', 'COUPNCD(A1,B1,2,1)')]), true);
    s.run();
    expect(s.read('C1')).toEqual(n(37755));
  });

  test('without the family, the run does not calculate the names', () => {
    const s = book(row(1, [f('A1', 'TBILLPRICE(39538,39600,0.09)')]), false, false);
    s.run({});
    expect(s.read('A1')).toMatchObject({
      reason: 'function-not-calculated',
      subject: 'TBILLPRICE',
    });
  });

  test('a cancelled run and a capped run publish no result', () => {
    const s = book(row(1, [c('A1', 39493), f('B1', 'YIELD(A1,43054,0.0575,94.6344,100,2,0)')]));
    const controller = new AbortController();
    controller.abort();
    const stop = (job: () => unknown) => {
      try {
        job();
      } catch (error) {
        return error;
      }
      return undefined;
    };
    const cancelled = stop(() => s.run(s.scope, new GraphBudget({}, controller.signal)));
    expect(cancelled).toBeInstanceOf(GraphStopped);
    expect((cancelled as GraphStopped).reason).toBe('cancelled');
    expect(s.read('B1')).toBeUndefined();
    const capped = stop(() => s.run({ ...s.scope, limits: { maxRunSteps: 10 } }));
    expect(capped).toBeInstanceOf(CapReached);
    expect((capped as CapReached).cap).toBe('run-steps');
    expect(s.read('B1')).toBeUndefined();
    s.run();
    near(s.read('B1'), 0.065, 6);
  });
});
