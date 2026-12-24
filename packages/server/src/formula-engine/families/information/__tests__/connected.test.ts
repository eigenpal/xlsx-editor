/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The information family in a connected run: a workbook built in memory, the function map of the
// run with the family and the dynamic references, edits, invalidation, cancellation and caps.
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

const FUNCTIONS = new Map([...DYNAMIC, ...entries()]);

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

function book(rows: string, enabled = true) {
  const { store, snapshot } = open(
    buildXlsx({ sheets: [{ name: 'Inputs', rows }], calcPr: 'calcMode="manual"' })
  );
  const engine = new ConnectedCalculation(enabled ? FUNCTIONS : undefined);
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
  return {
    engine,
    get frame() {
      return frame;
    },
    run(scope: RunScope = {}, budget = new GraphBudget()) {
      const proposal = finish(engine.prepare(frame, scope, budget));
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
const b = (value: boolean) => ({ kind: 'boolean' as const, value });

describe('connected information calls', () => {
  test('results, a dynamic reference, and a recalculation after an edit', () => {
    const s = book(
      row(1, [
        c('A1', 3),
        c('B1', 'x'),
        c('C1', true),
        f('D1', 'ISREF(INDIRECT("A1"))'),
        f('E1', 'TYPE(C1)'),
        f('F1', 'ISBLANK(G1)'),
        f('H1', 'N(I1)'),
        f('I1', 'A1*2'),
        f('J1', 'IF(ISNUMBER(A1),"number","other")'),
        f('K1', 'ERROR.TYPE(B1+1)'),
      ])
    );
    s.run();
    expect(s.read('D1')).toEqual(b(true));
    expect(s.read('E1')).toEqual(n(4));
    expect(s.read('F1')).toEqual(b(true));
    expect(s.read('H1')).toEqual(n(6));
    expect(s.read('J1')).toEqual({ kind: 'string' as const, text: 'number' });
    expect(s.read('K1')).toEqual(n(3));
    s.set(edit('G1', 5));
    expect(s.read('F1')).toBeUndefined();
    s.run();
    expect(s.read('F1')).toEqual(b(false));
    s.set(edit('A1', 4));
    s.run();
    expect(s.read('H1')).toEqual(n(8));
  });

  test('without the family, the run does not calculate the names', () => {
    const s = book(row(1, [f('A1', 'ISBLANK(B1)'), f('C1', 'TRUE()')]), false);
    s.run({});
    expect(s.read('A1')).toEqual({
      kind: 'unsupported',
      reason: 'function-not-calculated',
      subject: 'ISBLANK',
    });
    expect(s.read('C1')).toMatchObject({ reason: 'function-not-calculated', subject: 'TRUE' });
  });

  test('a selected branch keeps the reads that happened: ISREF reads no cell', () => {
    const s = book(
      row(1, [f('A1', 'IF(ISREF(B1),1,2)'), c('B1', 1), f('C1', 'IF(ISBLANK(B1),1,2)')])
    );
    const run = s.run();
    const reads = (address: string) => {
      const id = s.frame.index.at(at(address))!;
      return (run.reads.get(id) ?? []).flatMap((input) => input.areas);
    };
    expect(reads('A1')).toEqual([]);
    expect(reads('C1')).toEqual([{ top: 0, bottom: 0, left: 1, right: 1 }]);
    expect(s.read('A1')).toEqual(n(1));
    expect(s.read('C1')).toEqual(n(2));
    // Column 0 is A1 and column 2 is C1. Only C1 read B1.
    expect(s.set(edit('B1', 7))).toEqual([2]);
  });

  test('a cancelled run and a capped run publish no result', () => {
    const s = book(row(1, [c('A1', 1), f('B1', 'ISODD(A1)')]));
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
    const cancelled = stop(() => s.run({}, new GraphBudget({}, controller.signal)));
    expect(cancelled).toBeInstanceOf(GraphStopped);
    expect((cancelled as GraphStopped).reason).toBe('cancelled');
    expect(s.read('B1')).toBeUndefined();
    const capped = stop(() => s.run({ limits: { maxRunSteps: 2 } }));
    expect(capped).toBeInstanceOf(CapReached);
    expect((capped as CapReached).cap).toBe('run-steps');
    expect(s.read('B1')).toBeUndefined();
    s.run();
    expect(s.read('B1')).toEqual(b(true));
  });
});
