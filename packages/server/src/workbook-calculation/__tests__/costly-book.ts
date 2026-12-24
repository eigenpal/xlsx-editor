/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Functions with a declared cost for the work allowances on x:f (CT_CellFormula, ECMA-376 Part 1,
// 18.3.1.40). Each limit is exact and does not depend on a real function.
import { expect } from 'bun:test';
import { parseCellRef, type WorkbookOp } from '@xlsx-editor.dev/core/store';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { MAX_RUN_STEPS } from '../../formula-engine/engine-limits';
import { eager, type FunctionEntry } from '../../formula-engine/functions/table';
import { capture, open } from '../../workbook-source/__tests__/fixtures';
import { GraphBudget } from '../budget';
import type { Released } from '../committed-ops';
import { ConnectedCalculation } from '../connected';
import type { RunScope } from '../execute';
import { withAllowances } from '../work-allowance';

export const calls: string[] = [];
/** Add the values of each argument, and use one step for each unit of the sum. */
const work = (name: string, chunk: number): FunctionEntry =>
  eager(
    1,
    3,
    () => 'many',
    (args, context) => {
      let total = 0;
      for (const arg of args) {
        const stop = context.values(arg!, (v) => {
          if (v.kind === 'number') total += v.value;
        });
        if (stop) return stop;
      }
      calls.push(name);
      for (let left = total; left > 0; left -= chunk) context.counter.step(Math.min(left, chunk));
      return { kind: 'number', value: total };
    }
  );
export const entries = new Map([
  ['COSTLY', work('COSTLY', 100)],
  ['ATONCE', work('ATONCE', Number.POSITIVE_INFINITY)],
  ['PLAIN', work('PLAIN', 100)],
]);
// This one uses the steps while it reads, so a refusal leaves its range unfinished.
entries.set(
  'READING',
  eager(
    1,
    3,
    () => 'many',
    (args, context) => {
      let total = 0;
      for (const arg of args) {
        const stop = context.values(arg!, (v) => {
          if (v.kind !== 'number') return;
          context.counter.step(v.value);
          total += v.value;
        });
        if (stop) return stop;
      }
      return { kind: 'number', value: total };
    }
  )
);
export const functions = withAllowances(entries, ['COSTLY', 'ATONCE', 'READING']);

function finish<T>(job: Generator<void, T>) {
  let item = job.next();
  while (!item.done) item = job.next();
  return item.value;
}
export const n = (value: number) => ({ kind: 'number' as const, value });
export const refused = (subject = 'COSTLY') => ({
  kind: 'unsupported' as const,
  reason: 'work-limit' as const,
  subject,
});
export const blocked = (subject: string) => ({
  kind: 'unsupported' as const,
  reason: 'input-not-calculated' as const,
  subject,
});
export const f = (ref: string, text: string) => c(ref, 999, { f: text });
export const value = (ref: string, v: number): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'Inputs',
  ref,
  value: { type: 'number', value: v },
});

/** Cells in sheet order, as x:row (CT_Row, 18.3.1.73) stores them. */
export function line(at: number, cells: readonly string[]) {
  const col = (cell: string) => parseCellRef(/ r="([A-Z]+\d+)"/.exec(cell)![1]!)!.col;
  return row(
    at,
    [...cells].sort((a, b) => col(a) - col(b))
  );
}

export function book(rows: string) {
  calls.length = 0;
  const { store, snapshot } = open(
    buildXlsx({ sheets: [{ name: 'Inputs', rows }], calcPr: 'calcMode="manual"' })
  );
  const events: Released[] = [];
  store.subscribe((change) =>
    events.push({
      fromRevision: change.fromRevision + 1,
      toRevision: change.toRevision + 1,
      change,
    })
  );
  const engine = new ConnectedCalculation(functions);
  const sync = (s = capture(store)) =>
    finish(
      engine.synchronize(
        { revision: store.revision + 1, storeRevision: store.revision, snapshot: s },
        events.splice(0),
        new GraphBudget()
      )
    );
  let frame = sync(snapshot);
  const at = (ref: string) => ({ sheet: 'Inputs', ...parseCellRef(ref)! });
  const setup = (scope: RunScope = {}, budget = new GraphBudget()) =>
    finish(engine.prepare(frame, scope, budget));
  return {
    setup,
    run(scope: RunScope = {}) {
      calls.length = 0;
      const proposal = setup(scope);
      expect(finish(engine.commit(proposal, new GraphBudget(), () => true))).toBe(true);
      return proposal;
    },
    read: (ref: string) => engine.outcome(at(ref)),
    targets: (...refs: string[]) => ({ targets: new Set(refs.map((r) => frame.index.at(at(r))!)) }),
    set(...ops: WorkbookOp[]) {
      const result = store.transact(ops);
      if (!result.ok) throw Error(JSON.stringify(result));
      frame = sync();
    },
  };
}
export const HUGE = MAX_RUN_STEPS + 1;
export const circular = { kind: 'unsupported' as const, reason: 'circular-reference' as const };
