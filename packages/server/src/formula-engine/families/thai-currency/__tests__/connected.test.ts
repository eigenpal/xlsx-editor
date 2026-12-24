/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The Thai currency family through a connected calculation: the entries are the function map that
// the constructor of `ConnectedCalculation` takes, over a synthetic workbook in manual calculation
// mode. A cold run calculates each formula of a new graph. A warm run after an edit calculates only
// the formulas that read the edited cell, and keeps the other results.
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
const text = (value: string) => ({ kind: 'string' as const, text: value });
const number = (ref: string, value: number): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'Inputs',
  ref,
  value: { type: 'number', value },
});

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
    /** Run and commit; the count of formulas that the run calculated. */
    run(scope: RunScope = {}) {
      const proposal = finish(engine.prepare(frame, scope, new GraphBudget()));
      expect(finish(engine.commit(proposal, new GraphBudget(), () => true))).toBe(true);
      return proposal.results.size;
    },
    read: (address: string) => engine.outcome(at(address)),
    set(...ops: WorkbookOp[]) {
      const result = store.transact(ops);
      if (!result.ok) throw Error(JSON.stringify(result));
      frame = sync();
    },
  };
}

const ROWS =
  row(1, [c('A1', 1234), f('B1', 'BAHTTEXT(A1)'), f('C1', 'BAHTTEXT(-A1/100)')]) +
  row(2, [c('A2', 21), f('B2', 'BAHTTEXT(A2)'), f('C2', 'LEN(BAHTTEXT(A2))')]);

describe('Thai currency family in a connected calculation', () => {
  test('a cold run calculates each call, and a warm run only the calls of the edited cell', () => {
    const s = book(ROWS);
    // Cold: the new graph calculates its four formulas.
    expect(s.run()).toBe(4);
    expect(s.read('B1')).toEqual(text('หนึ่งพันสองร้อยสามสิบสี่บาทถ้วน'));
    expect(s.read('C1')).toEqual(text('ลบสิบสองบาทสามสิบสี่สตางค์'));
    expect(s.read('B2')).toEqual(text('ยี่สิบเอ็ดบาทถ้วน'));
    // ยี่สิบเอ็ดบาทถ้วน has 17 code units.
    expect(s.read('C2')).toEqual({ kind: 'number', value: 17 });

    // Warm: an edit of A2 calculates B2 and C2 again, and keeps B1 and C1.
    s.set(number('A2', 1000001));
    expect(s.run()).toBe(2);
    expect(s.read('B2')).toEqual(text('หนึ่งล้านเอ็ดบาทถ้วน'));
    expect(s.read('C2')).toEqual({ kind: 'number', value: 20 });
    expect(s.read('B1')).toEqual(text('หนึ่งพันสองร้อยสามสิบสี่บาทถ้วน'));

    // Warm: an edit of A1 to a value of 10^15 baht or more refuses B1, and C1 still calculates.
    s.set(number('A1', 1e15));
    expect(s.run()).toBe(2);
    expect(s.read('B1')).toMatchObject({
      reason: 'function-not-calculated',
      subject: 'BAHTTEXT',
    });
    expect(s.read('C1')).toEqual(text('ลบสิบล้านล้านบาทถ้วน'));

    // A full run is cold again on the same graph, with the same results.
    expect(s.run({ full: true })).toBe(4);
    expect(s.read('B2')).toEqual(text('หนึ่งล้านเอ็ดบาทถ้วน'));
    expect(s.read('C1')).toEqual(text('ลบสิบล้านล้านบาทถ้วน'));
  });

  test('without the family the call is not calculated, and each graph keeps its table', () => {
    const rows = row(1, [c('A1', 5), f('B1', 'BAHTTEXT(A1)')]);
    const without = book(rows, null);
    without.run();
    expect(without.read('B1')).toMatchObject({
      reason: 'function-not-calculated',
      subject: 'BAHTTEXT',
    });
    without.set(number('A1', 6));
    without.run();
    expect(without.read('B1')).toMatchObject({ reason: 'function-not-calculated' });
    const s = book(rows);
    s.run();
    expect(s.read('B1')).toEqual(text('ห้าบาทถ้วน'));
  });

  test('a step cap or a text cap gives no partial value, and a cancelled proposal none', () => {
    const s = book(row(1, [c('A1', 1234), f('B1', 'BAHTTEXT(A1)')]));
    const proposal = s.setup({});
    s.engine.cancel(proposal);
    expect(finish(s.engine.commit(proposal, new GraphBudget(), () => true))).toBe(false);
    expect(s.read('B1')).toBeUndefined();
    for (const limits of [{ maxRunSteps: 20 }, { maxTextCodeUnits: 30 }]) {
      let stopped: unknown;
      try {
        s.setup({ limits });
      } catch (error) {
        stopped = error;
      }
      expect(stopped).toBeInstanceOf(CapReached);
      expect(s.read('B1')).toBeUndefined();
    }
    // The 31 code units of the result fit a text cap of 31.
    s.run({ limits: { maxTextCodeUnits: 31 } });
    expect(s.read('B1')).toEqual(text('หนึ่งพันสองร้อยสามสิบสี่บาทถ้วน'));
  });
});
