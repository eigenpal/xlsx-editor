/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The arithmetic family through a connected calculation: the entries are the custom functions of
// `RunScope.functions`, over a synthetic workbook in manual calculation mode.
import { describe, expect, test } from 'bun:test';
import { parseCellRef, type WorkbookOp } from '@xlsx-editor.dev/core/store';
import { buildXlsx, c, row } from '../../../../../../../scripts/fixtures/builder.ts';
import { capture, open } from '../../../../workbook-source/__tests__/fixtures';
import { GraphBudget } from '../../../../workbook-calculation/budget';
import { ConnectedCalculation } from '../../../../workbook-calculation/connected';
import type { Released } from '../../../../workbook-calculation/committed-ops';
import type { RunScope } from '../../../../workbook-calculation/execute';
import { CapReached } from '../../../engine-limits';
import type { CellRef } from '../../../source';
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

describe('arithmetic family in a connected calculation', () => {
  test('custom functions calculate, recalculate after an edit, and keep the first set', () => {
    const s = book(
      row(1, [
        c('A1', 0.5),
        f('B1', 'COMBIN(8,2)*ACOS(A1)/PI()'),
        f('C1', 'GCD(A1:A2,36)'),
        f('D1', 'ROMAN(A2)'),
        f('E1', 'ABS(-3)'),
      ]) + row(2, [c('A2', 24)])
    );
    const scope: RunScope = {};
    s.run(scope);
    // COMBIN(8,2) * (pi/3) / pi = 28/3, at the precision of its doubles.
    const b1 = s.read('B1');
    expect(b1 && 'value' in b1 && Number((b1.value as number).toPrecision(15))).toBe(
      9.33333333333333
    );
    // GCD of 0.5 (truncated to 0), 24 and 36.
    expect(s.read('C1')).toEqual(n(12));
    expect(s.read('D1')).toEqual({ kind: 'string', text: 'XXIV' });
    expect(s.read('E1')).toEqual(n(3));
    s.set({ op: 'setCellValue', sheet: 'Inputs', ref: 'A2', value: { type: 'number', value: 9 } });
    s.run(scope);
    expect(s.read('C1')).toEqual(n(9));
    expect(s.read('D1')).toEqual({ kind: 'string', text: 'IX' });
  });

  test('without the family the calls are not calculated; RAND needs a host sample', () => {
    const rows = row(1, [f('A1', 'SQRT(16)'), f('B1', 'RAND()'), f('C1', 'RANDBETWEEN(1,6)')]);
    let s = book(rows, null);
    s.run({});
    expect(s.read('A1')).toMatchObject({ reason: 'function-not-calculated', subject: 'SQRT' });
    // Each graph has a fixed table.
    s.run({});
    expect(s.read('A1')).toMatchObject({ reason: 'function-not-calculated', subject: 'SQRT' });
    s = book(rows);
    s.run({ full: true });
    expect(s.read('A1')).toEqual(n(4));
    expect(s.read('B1')).toMatchObject({ reason: 'function-not-calculated', subject: 'RAND' });
    const sample = (position: CellRef) => (position.col + 1) / 8;
    s = book(rows, entries({ sample }));
    s.run({ full: true });
    // B1 is column 1: 2/8. C1 is column 2: 1 + floor(3/8 * 6) = 3.
    expect(s.read('B1')).toEqual(n(0.25));
    expect(s.read('C1')).toEqual(n(3));
  });

  test('a cancelled proposal publishes no result, and a step cap gives no partial value', () => {
    const s = book(row(1, [f('A1', 'FACT(170)'), f('B1', 'SQRT(16)')]));
    const proposal = s.setup({});
    s.engine.cancel(proposal);
    expect(finish(s.engine.commit(proposal, new GraphBudget(), () => true))).toBe(false);
    expect(s.read('A1')).toBeUndefined();
    expect(s.read('B1')).toBeUndefined();
    // FACT(170) takes 170 steps for its factors: a cap of 100 steps stops the run, with no proposal.
    let stopped: unknown;
    try {
      s.setup({ limits: { maxRunSteps: 100 } });
    } catch (error) {
      stopped = error;
    }
    expect(stopped).toBeInstanceOf(CapReached);
    expect(s.read('A1')).toBeUndefined();
    s.run({});
    expect(s.read('B1')).toEqual(n(4));
    expect(s.read('A1')).toMatchObject({ kind: 'number' });
  });
});
