/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { expect, test } from 'bun:test';
import { formatCellRef, parseCellRef } from '@xlsx-editor.dev/core/store';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { capture, open } from '../../workbook-source/__tests__/fixtures';
import { GraphBudget } from '../budget';
import { ConnectedCalculation } from '../connected';
import type { RunScope } from '../execute';

function finish<T>(job: Generator<void, T>): T {
  let item = job.next();
  while (!item.done) item = job.next();
  return item.value;
}
const n = (value: number) => ({ kind: 'number' as const, value });
const f = (ref: string, text: string) => c(ref, 999, { f: text });

test('a volatile input can end and start a proven cycle without an edit', () => {
  // NOW changes between two requests (ECMA-376 Part 1, 18.17.7.234). IF evaluates only the
  // selected branch (18.17.7.147).
  const { store } = open(
    buildXlsx({
      calcPr: 'calcMode="manual"',
      sheets: [
        {
          name: 'Inputs',
          rows: row(1, [
            f('A1', 'IF(NOW()>10,B1,7)'),
            f('B1', 'A1+1'),
            f('C1', 'D1+1'),
            f('D1', 'C1'),
          ]),
        },
      ],
    })
  );
  const engine = new ConnectedCalculation();
  const view = {
    revision: store.revision + 1,
    storeRevision: store.revision,
    snapshot: capture(store),
  };
  const frame = finish(engine.synchronize(view, [], new GraphBudget()));
  const at = (ref: string) => ({ sheet: 'Inputs', ...parseCellRef(ref)! });
  const run = (scope: RunScope) => {
    const candidate = finish(engine.prepare(frame, scope, new GraphBudget()));
    expect(finish(engine.commit(candidate, new GraphBudget(), () => true))).toBe(true);
    return [...candidate.results.keys()].map((id) => formatCellRef(frame.index.formula(id).ref));
  };
  const circular = { kind: 'unsupported', reason: 'circular-reference' };
  const read = () => ['A1', 'B1', 'C1', 'D1'].map((ref) => engine.outcome(at(ref)) as unknown);
  for (let i = 0; i < 2; i++) {
    run({ now: 20, retry: true });
    expect(read()).toEqual(Array(4).fill(circular));
    // No volatile input reaches the other cycle, so its proof stands.
    expect(run({ now: 5, retry: true })).toEqual(['A1', 'B1']);
    expect(read()).toEqual([n(7), n(8), circular, circular]);
  }
  // A forced member finds the others of its cycle again.
  const targets = new Set([frame.index.at(at('C1'))!]);
  expect(run({ targets, forceTargets: true, now: 5 }).sort()).toEqual(['C1', 'D1']);
  expect(read().slice(2)).toEqual([circular, circular]);
});
