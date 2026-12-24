/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// This test limits the function map to the lookup family and dynamic references.
// The stored text keeps its saved prefix, which the parser folds (design D2). A call reports the
// reads that it makes, so an edit of a key past a forward match, or of a value for no match that
// it did not evaluate, leaves its result proven. ECMA-376 does not define these lookup names.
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

const text = (text: string) => ({ kind: 'string' as const, text });

describe('connected extension lookups', () => {
  function sample(formulas: string) {
    return book(
      row(1, [c('A1', 1), c('B1', 10), c('Z1', 99)]) +
        row(2, [c('A2', 3), c('B2', 30)]) +
        row(3, [c('A3', 5), c('B3', 50)]) +
        formulas
    );
  }

  test('XLOOKUP follows its selected inputs only', () => {
    const s = sample(row(5, [f('D5', '_xlfn.XLOOKUP(3,A1:A3,B1:B3,Z1)')]));
    s.run();
    expect(s.read('D5')).toEqual(n(30));
    // The forward match read A1:A2 and B2: A3, B3 and the value for no match are not inputs.
    expect(s.set(edit('B3', 51))).not.toContain('D5');
    expect(s.set(edit('Z1', 98))).not.toContain('D5');
    expect(s.set(edit('B2', 31))).toContain('D5');
    s.run();
    expect(s.read('D5')).toEqual(n(31));
    expect(s.set(edit('A2', 4))).toContain('D5');
    s.run();
    expect(s.read('D5')).toEqual(n(98));
    // Now the search read every key, and took the value for no match.
    expect(s.set(edit('A3', 3))).toContain('D5');
    s.run();
    expect(s.read('D5')).toEqual(n(51));
  });

  test('XMATCH in reverse reads the whole line', () => {
    const s = sample(row(5, [f('D5', '_xlfn.XMATCH(3,A1:A3,0,-1)'), f('E5', 'XMATCH(3,A1:A3)')]));
    s.run();
    expect(s.read('D5')).toEqual(n(2));
    expect(s.read('E5')).toEqual(n(2));
    expect(s.set(edit('A3', 3)).sort()).toEqual(['D5']);
    s.run();
    expect(s.read('D5')).toEqual(n(3));
    expect(s.read('E5')).toEqual(n(2));
  });

  test('a refused form stays not calculated', () => {
    const s = sample(
      row(5, [f('D5', 'XLOOKUP(3,A1:A3,B1:B2)'), f('E5', 'XLOOKUP("b",A1:A3,B1:B3,"none")')])
    );
    s.run();
    expect(s.read('D5')).toEqual({
      kind: 'unsupported',
      reason: 'function-not-calculated',
      subject: 'XLOOKUP',
    });
    expect(s.read('E5')).toEqual(text('none'));
  });

  test('a run past its step cap stops with no proof', () => {
    const s = sample(row(5, [f('D5', 'XLOOKUP(5,A1:A3,B1:B3)')]));
    expect(() => s.setup({ limits: { maxRunSteps: 3 } })).toThrow(CapReached);
    expect(s.read('D5')).toBeUndefined();
    s.run();
    expect(s.read('D5')).toEqual(n(50));
  });
});
