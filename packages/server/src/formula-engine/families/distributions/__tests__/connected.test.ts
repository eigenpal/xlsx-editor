/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The distributions family through a connected calculation: the entries are the custom functions
// of `RunScope.functions`, over a synthetic workbook in manual calculation mode.
import { describe, expect, test } from 'bun:test';
import { parseCellRef, type WorkbookOp } from '@xlsx-editor.dev/core/store';
import { buildXlsx, c, row } from '../../../../../../../scripts/fixtures/builder.ts';
import { capture, open } from '../../../../workbook-source/__tests__/fixtures';
import { GraphBudget } from '../../../../workbook-calculation/budget';
import { ConnectedCalculation } from '../../../../workbook-calculation/connected';
import type { Released } from '../../../../workbook-calculation/committed-ops';
import type { RunScope } from '../../../../workbook-calculation/execute';
import { CapReached } from '../../../engine-limits';
import { entries } from '../index';

function finish<T>(job: Generator<void, T>) {
  let item = job.next();
  while (!item.done) item = job.next();
  return item.value;
}
const at = (address: string) => ({ sheet: 'Inputs', ...parseCellRef(address)! });
const f = (ref: string, text: string) => c(ref, 999, { f: text });

/** A book of one sheet with a connected engine, as the connected calculation tests build it. */
function book(rows: string, family: ReturnType<typeof entries> | null = entries()) {
  const { store, snapshot } = open(
    buildXlsx({ sheets: [{ name: 'Inputs', rows }], calcPr: 'calcMode="manual"' })
  );
  const engine = new ConnectedCalculation(family ?? undefined);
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
        new GraphBudget(),
        false
      )
    );
  let frame = sync(snapshot);
  return {
    engine,
    setup: (scope: RunScope) => finish(engine.prepare(frame, scope, new GraphBudget())),
    run(scope: RunScope) {
      const proposal = finish(engine.prepare(frame, scope, new GraphBudget()));
      expect(finish(engine.commit(proposal, new GraphBudget(), () => true))).toBe(true);
    },
    read: (address: string) => engine.outcome(at(address)),
    set(...ops: WorkbookOp[]) {
      const result = store.transact(ops);
      if (!result.ok) throw Error(JSON.stringify(result));
      frame = sync();
    },
  };
}
const n = (value: number) => ({ kind: 'number' as const, value });
/** The number of a cell outcome, or NaN. */
function numberOf(outcome: unknown): number {
  return outcome && typeof outcome === 'object' && 'value' in outcome
    ? Number((outcome as { value: unknown }).value)
    : Number.NaN;
}
const near = (actual: number, expected: number, rel: number) =>
  expect(Math.abs(actual - expected)).toBeLessThanOrEqual(rel * Math.abs(expected));

describe('distributions family in a connected calculation', () => {
  test('custom functions calculate, recalculate after an edit, and keep the first set', () => {
    const s = book(
      row(1, [
        c('A1', 2),
        f('B1', 'CHIDIST(A1,2)'),
        f('C1', 'TINV(0.5,A2)'),
        f('D1', 'FTEST(A1:A3,{1,2,4})'),
        f('E1', 'ABS(-3)'),
      ]) +
        row(2, [c('A2', 1)]) +
        row(3, [c('A3', 3)])
    );
    const scope: RunScope = {};
    s.run(scope);
    // The upper tail of chi-square with 2 degrees is exp(-x/2): exp(-1).
    near(numberOf(s.read('B1')), 0.36787944117144233, 1e-14);
    // With 1 degree, T is the Cauchy distribution: P(|T| > 1) = 1/2.
    near(numberOf(s.read('C1')), 1, 1e-13);
    // Variances 1 and 7/3, with 2 and 2 degrees: 2 P(F > 7/3) = 2 (1 - 7/10) = 0.6.
    near(numberOf(s.read('D1')), 0.6, 1e-14);
    expect(s.read('E1')).toEqual(n(3));
    s.set({ op: 'setCellValue', sheet: 'Inputs', ref: 'A1', value: { type: 'number', value: 4 } });
    s.run(scope);
    near(numberOf(s.read('B1')), 0.1353352832366127, 1e-14);
    // Variances 7/3 and 7/3: F = 1, and the two-tailed probability is 1.
    near(numberOf(s.read('D1')), 1, 1e-14);
  });

  test('without the family the calls are not calculated', () => {
    const rows = row(1, [f('A1', 'GAMMALN(4)'), f('B1', 'T.DIST(1,1,TRUE)')]);
    let s = book(rows, null);
    s.run({});
    expect(s.read('A1')).toMatchObject({ reason: 'function-not-calculated', subject: 'GAMMALN' });
    // Each graph has a fixed table.
    s = book(rows);
    s.run({ full: true });
    // GAMMALN(4) = ln 3! = ln 6.
    near(numberOf(s.read('A1')), 1.791759469228055, 1e-15);
    // This run includes only the legacy distribution entries.
    expect(s.read('B1')).toMatchObject({ reason: 'function-not-calculated', subject: 'T.DIST' });
  });

  test('a cancelled proposal publishes no result, and a step cap gives no partial value', () => {
    const s = book(row(1, [f('A1', 'CHIDIST(1E+9,1E+9)'), f('B1', 'GAMMALN(4)')]));
    const proposal = s.setup({});
    s.engine.cancel(proposal);
    expect(finish(s.engine.commit(proposal, new GraphBudget(), () => true))).toBe(false);
    expect(s.read('A1')).toBeUndefined();
    expect(s.read('B1')).toBeUndefined();
    // The series of A1 takes 10000 steps: a cap of 5000 steps stops the run, with no proposal.
    let stopped: unknown;
    try {
      s.setup({ limits: { maxRunSteps: 5000 } });
    } catch (error) {
      stopped = error;
    }
    expect(stopped).toBeInstanceOf(CapReached);
    expect(s.read('A1')).toBeUndefined();
    s.run({});
    near(numberOf(s.read('B1')), 1.791759469228055, 1e-15);
    // The series does not converge inside its bound: the call is refused, not approximated.
    expect(s.read('A1')).toMatchObject({ reason: 'function-not-calculated', subject: 'CHIDIST' });
  });
});
