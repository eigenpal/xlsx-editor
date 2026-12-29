/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The cash flow family through a connected calculation: a synthetic loan and a list of cash
// flows, the family as the functions of the run scope, a chain from PMT into RATE, an edit of the
// rate, an open call, cancellation, and the step cap. Each expected value comes from a formula
// that the test computes with plain powers.
import { describe, expect, test } from 'bun:test';
import type { WorkbookOp } from '@xlsx-editor.dev/core/store';
import { buildXlsx, c, row } from '../../../../../../../scripts/fixtures/builder.ts';
import { capture, open } from '../../../../workbook-source/__tests__/fixtures';
import { GraphBudget, GraphStopped } from '../../../../workbook-calculation/budget';
import type { Released } from '../../../../workbook-calculation/committed-ops';
import { ConnectedCalculation } from '../../../../workbook-calculation/connected';
import type { RunScope } from '../../../../workbook-calculation/execute';
import { CapReached } from '../../../engine-limits';
import { testFunctions } from './cashflow-eval';

function finish<T>(job: Generator<void, T>) {
  let item = job.next();
  while (!item.done) item = job.next();
  return item.value;
}

const ROWS =
  row(1, [c('A1', 0.005), c('B1', 999, { f: 'PMT(A1,A2,A3)' }), c('C1', -1000)]) +
  row(2, [c('A2', 36), c('B2', 999, { f: 'CUMIPMT(A1,A2,A3,1,12,0)' }), c('C2', 300)]) +
  row(3, [c('A3', 10000), c('B3', 999, { f: 'RATE(A2,B1,A3)' }), c('C3', 400)]) +
  row(4, [c('B4', 999, { f: 'NPV(A1,C2:C5)+C1' }), c('C4', 500)]) +
  row(5, [c('B5', 999, { f: 'IRR(C1:C5)' })]) +
  row(6, [c('B6', 999, { f: 'PMT(A1,A2,A3,0,2)' })]);

function book() {
  const { store, snapshot } = open(
    buildXlsx({ sheets: [{ name: 'Loan', rows: ROWS }], calcPr: 'calcMode="manual"' })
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
      return engine.outcome({ sheet: 'Loan', row: Number(r) - 1, col: col!.charCodeAt(0) - 65 });
    },
    number(ref: string) {
      const outcome = this.read(ref) as { kind: string; value?: number } | undefined;
      return outcome?.kind === 'number' ? outcome.value! : Number.NaN;
    },
    set(op: WorkbookOp) {
      const result = store.transact([op]);
      if (!result.ok) throw Error(JSON.stringify(result));
      frame = sync();
    },
  };
}

/** The payment of a loan of `pv` over `n` periods at `rate`, with plain powers. */
const payment = (rate: number, n: number, pv: number) => {
  const g = Math.pow(1 + rate, n);
  return (-pv * g * rate) / (g - 1);
};

/** The interest of the first `k` payments, period by period. */
function interest(rate: number, n: number, pv: number, k: number) {
  const p = payment(rate, n, pv);
  let balance = pv;
  let sum = 0;
  for (let i = 0; i < k; i += 1) {
    sum -= balance * rate;
    balance = balance * (1 + rate) + p;
  }
  return sum;
}

const near = (value: number, expected: number, relative: number) =>
  expect(Math.abs(value - expected)).toBeLessThanOrEqual(
    relative * Math.max(1, Math.abs(expected))
  );

describe('a connected calculation', () => {
  test('calculates, and recalculates after an edit of the rate', () => {
    const b = book();
    b.run();
    near(b.number('B1'), payment(0.005, 36, 10000), 1e-13);
    near(b.number('B2'), interest(0.005, 36, 10000, 12), 1e-12);
    // RATE reads the PMT cell and returns the rate of A1.
    near(b.number('B3'), 0.005, 1e-12);
    near(b.number('B4'), -1000 + 300 / 1.005 + 400 / 1.005 ** 2 + 500 / 1.005 ** 3, 1e-13);
    const irr = b.number('B5');
    near(-1000 + 300 / (1 + irr) + 400 / (1 + irr) ** 2 + 500 / (1 + irr) ** 3, 0, 1e-10);
    expect(b.read('B6')).toEqual({
      kind: 'unsupported',
      reason: 'function-not-calculated',
      subject: 'PMT',
    });

    b.set({ op: 'setCellValue', sheet: 'Loan', ref: 'A1', value: { type: 'number', value: 0.01 } });
    b.run();
    near(b.number('B1'), payment(0.01, 36, 10000), 1e-13);
    near(b.number('B2'), interest(0.01, 36, 10000, 12), 1e-12);
    near(b.number('B3'), 0.01, 1e-12);
    // A positive flow at the start leaves IRR with no change of sign: open.
    b.set({ op: 'setCellValue', sheet: 'Loan', ref: 'C1', value: { type: 'number', value: 1000 } });
    b.run();
    expect(b.read('B5')).toEqual({
      kind: 'unsupported',
      reason: 'function-not-calculated',
      subject: 'IRR',
    });
  });

  test('a cancelled run publishes nothing', () => {
    const b = book();
    const controller = new AbortController();
    controller.abort();
    expect(() => b.setup({}, new GraphBudget({}, controller.signal))).toThrow(GraphStopped);
    expect(b.read('B1')).toBeUndefined();
  });

  test('a run past the step cap stops with the cap', () => {
    const b = book();
    expect(() => b.setup({ limits: { maxRunSteps: 30 } })).toThrow(CapReached);
    expect(b.read('B1')).toBeUndefined();
  });
});
