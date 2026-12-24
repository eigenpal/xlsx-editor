/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The lookup and reference family in a connected calculation: the family is the function map of
// the run scope, with the dynamic references of the connected engine. A selecting call reports
// only the reads that it makes, so an edit of an argument that it did not select leaves its
// result proven (ECMA-376 Part 1, 18.17.7.39).
import { describe, expect, test } from 'bun:test';
import { formatCellRef, parseCellRef, type WorkbookOp } from '@xlsx-editor.dev/core/store';
import { buildXlsx, c, row } from '../../../../../../../scripts/fixtures/builder.ts';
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
const at = (address: string) => ({ sheet: 'Inputs', ...parseCellRef(address)! });
const edit = (ref: string, value: number): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'Inputs',
  ref,
  value: { type: 'number', value },
});
const f = (ref: string, text: string) => c(ref, 999, { f: text });

function book(rows: string) {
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
  const sync = (s = capture(store)) =>
    finish(
      engine.synchronize(
        { revision: store.revision + 1, storeRevision: store.revision, snapshot: s },
        events.splice(0),
        new GraphBudget()
      )
    );
  let frame = sync(snapshot);
  const setup = (scope: RunScope = {}) =>
    finish(engine.prepare(frame, { ...scope }, new GraphBudget()));
  return {
    engine,
    setup,
    run(scope: RunScope = {}) {
      const proposal = setup(scope);
      expect(finish(engine.commit(proposal, new GraphBudget(), () => true))).toBe(true);
    },
    read: (address: string) => engine.outcome(at(address)),
    set(...ops: WorkbookOp[]) {
      const result = store.transact(ops);
      if (!result.ok) throw Error(JSON.stringify(result));
      frame = sync();
      return Array.from(frame.invalidated, (id) => {
        const ref = frame.index.formula(id).ref;
        return formatCellRef(ref);
      }).sort();
    },
  };
}

describe('connected lookup and reference functions', () => {
  test('CHOOSE reports the selected argument only', () => {
    const s = book(row(1, [c('A1', 1), c('B1', 10), c('C1', 20), f('D1', 'CHOOSE(A1,B1,C1)')]));
    s.run();
    expect(s.read('D1')).toEqual(n(10));
    expect(s.set(edit('C1', 21))).not.toContain('D1');
    expect(s.read('D1')).toEqual(n(10));
    expect(s.set(edit('B1', 11))).toContain('D1');
    s.run();
    expect(s.read('D1')).toEqual(n(11));
    expect(s.set(edit('A1', 2))).toContain('D1');
    s.run();
    expect(s.read('D1')).toEqual(n(21));
    expect(s.set(edit('B1', 12))).not.toContain('D1');
    expect(s.set(edit('C1', 22))).toContain('D1');
  });

  test('a selected formula input is calculated before the reader', () => {
    const s = book(
      row(1, [
        c('A1', 2),
        f('B1', 'ROW()*100'),
        f('C1', 'COLUMNS(F1:J1)'),
        f('D1', 'CHOOSE(A1,B1,C1)'),
      ])
    );
    s.run();
    expect(s.read('B1')).toEqual(n(100));
    expect(s.read('D1')).toEqual(n(5));
  });

  test('LOOKUP and ADDRESS follow edits of their inputs', () => {
    const s = book(
      row(1, [
        c('A1', 1),
        c('B1', 10),
        f('D1', 'LOOKUP(4,A1:A3,B1:B3)'),
        f('E1', 'ADDRESS(D1,2)'),
      ]) +
        row(2, [c('A2', 3), c('B2', 30)]) +
        row(3, [c('A3', 5), c('B3', 50)])
    );
    s.run();
    expect(s.read('D1')).toEqual(n(30));
    expect(s.read('E1')).toEqual({ kind: 'string', text: '$B$30' });
    expect(s.set(edit('B2', 7))).toEqual(['D1', 'E1']);
    s.run();
    expect(s.read('E1')).toEqual({ kind: 'string', text: '$B$7' });
  });

  test('a cancelled proposal publishes no proof', () => {
    const s = book(row(1, [c('A1', 1), f('B1', 'CHOOSE(A1,7,8)')]));
    const proposal = s.setup();
    s.engine.cancel(proposal);
    expect(finish(s.engine.commit(proposal, new GraphBudget(), () => true))).toBe(false);
    expect(s.read('B1')).toBeUndefined();
    s.run();
    expect(s.read('B1')).toEqual(n(7));
  });

  test('a run past its step cap stops with no proof', () => {
    const s = book(row(1, [c('A1', 1), f('B1', 'LOOKUP(A1,A1:A3,A1:A3)'), f('C1', 'ROWS(A:A)')]));
    expect(() => s.setup({ limits: { maxRunSteps: 3 } })).toThrow(CapReached);
    expect(s.read('B1')).toBeUndefined();
    s.run();
    expect(s.read('B1')).toEqual(n(1));
    expect(s.read('C1')).toEqual(n(1048576));
  });
});
