// Shared inputs of the tests of this folder: a run record and a small known report. Test-side.

import { createActionCollector } from './collector.ts';
import type { ActionReport, RunRecord } from './schema.ts';

/** The run record of the tests: a synthetic fixture, no view, one sample. */
export const RUN: RunRecord = {
  revision: 'worktree',
  profile: 'bun',
  instrumentation: 'events',
  capabilities: [],
  fixture: { id: 'trace.accounting', digest: null },
  seed: 7,
  viewport: null,
  warmup: 0,
  samples: 1,
};

/** A small complete report: one action, two spans, work, a shared build with a join, a hit. */
export function knownReport(): ActionReport {
  let t = 0;
  const c = createActionCollector({ run: RUN, clock: () => (t += 1) });
  const a = c.startAction('grid.commit');
  const s1 = c.openSpan(a, { owner: 'store', caller: 'store.transact', phase: 'transact' });
  c.work(s1, 'builds', 'build', 1, { read: 'store.sheet-index' });
  c.work(s1, 'cells', 'cell', 40, { read: 'store.sheet-index' });
  const s2 = c.openSpan(a, {
    owner: 'layout',
    caller: 'layout.window',
    phase: 'layout',
    causes: [s1],
  });
  const input = c.inputId({});
  c.cacheBuild('layout', 'layout.sorted-keys', 'started');
  c.cacheRequest(s2, {
    owner: 'layout',
    read: 'layout.sorted-keys',
    input,
    outcome: 'miss',
    reason: 'cold',
    visits: 40,
  });
  c.cacheRequest(s2, {
    owner: 'layout',
    read: 'layout.sorted-keys',
    input,
    outcome: 'join',
    visits: 40,
  });
  c.cacheBuild('layout', 'layout.sorted-keys', 'completed');
  c.cacheEntries({
    owner: 'layout',
    read: 'layout.sorted-keys',
    admitted: 1,
    chargedBytes: 400,
    chargeMethod: 'structural-v1',
  });
  c.cacheRequest(s2, {
    owner: 'layout',
    read: 'layout.sorted-keys',
    input,
    outcome: 'hit',
    visits: 0,
  });
  c.mark(a, 'firstResponse');
  c.closeSpan(s2, 'published');
  c.closeSpan(s1);
  c.endAction(a, 'completed');
  return c.report();
}
