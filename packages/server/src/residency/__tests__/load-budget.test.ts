/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A launch that loaded its checkpoint past the maintenance budgets (`overBudget`) counts as a loss
// at the checkpoint revision, so repeated restores and recoveries stop at the loss limit. Trusted
// hook doubles and a manual clock. No process starts. Each case has a control.
import { describe, expect, test } from 'bun:test';
import { harness, key } from './doubles.ts';

type H = ReturnType<typeof harness>;
const S = key(1).session;

async function stored(h: H, revision: number) {
  h.hooks.revision = revision;
  if (!(await h.manager.activate(key(1))).ok) throw new Error('activate');
  if (!(await h.manager.evict(S)).ok) throw new Error('evict');
}

/** Each restore after the first launch: `over` loads past the budgets, `fail` without them. */
function outcomes(h: H, plan: readonly ('over' | 'fail' | 'ok')[]) {
  const left = [...plan];
  h.hooks.launchOutcome = () => {
    const next = left.shift() ?? 'ok';
    if (next === 'ok') return { kind: 'launched', isolationVerified: true };
    return { kind: 'failed', reclaimed: true, overBudget: next === 'over' };
  };
}

describe('loads past the maintenance budgets', () => {
  test('two restores past the budgets quarantine the revision; plain failures do not', async () => {
    for (const kind of ['over', 'fail'] as const) {
      const h = harness();
      await stored(h, 4);
      outcomes(h, [kind, kind, kind]);
      const answers: string[] = [];
      for (let i = 0; i < 3; i++) {
        const r = await h.manager.activate(key(1));
        answers.push(r.ok ? 'ok' : r.reason);
      }
      const launches = h.hooks.calls.filter((c) => c.hook === 'launch').length;
      if (kind === 'over') {
        expect(answers).toEqual(['launch-failed', 'launch-failed', 'quarantined']);
        expect(launches).toBe(3); // The first launch and two restores.
      } else {
        expect(answers).toEqual(['launch-failed', 'launch-failed', 'launch-failed']);
        expect(launches).toBe(4);
      }
      // The idle region still holds the durable state, and no slot stays.
      expect(h.manager.inspect(S)).toMatchObject({ phase: 'stored', holdsWorkerSlot: false });
      expect(h.manager.counters().workerLosses).toBe(0);
    }
  });

  test('the charge is by revision: a later checkpoint starts a new count', async () => {
    for (const next of [4, 5] as const) {
      const h = harness();
      await stored(h, 4);
      outcomes(h, ['over', 'ok']);
      expect(await h.manager.activate(key(1))).toMatchObject({ reason: 'launch-failed' });
      expect(await h.manager.activate(key(1))).toMatchObject({ ok: true });
      h.hooks.revision = next;
      expect((await h.manager.evict(S)).ok).toBe(true);
      outcomes(h, ['over', 'ok']);
      expect(await h.manager.activate(key(1))).toMatchObject({ reason: 'launch-failed' });
      // The same revision has its second charge now. A new revision has its first.
      const last = await h.manager.activate(key(1));
      expect([next, last.ok ? 'ok' : last.reason]).toEqual([
        next,
        next === 4 ? 'quarantined' : 'ok',
      ]);
    }
  });

  test('a recovery past the budgets counts with the loss before it', async () => {
    for (const kind of ['over', 'ok'] as const) {
      const h = harness();
      h.hooks.revision = 6;
      if (!(await h.manager.activate(key(1))).ok) throw new Error('activate');
      const launch = h.hooks.launchOf(S);
      await h.manager.reportWorkerLost(S, { launch, reclaimed: true, revision: 6 });
      outcomes(h, [kind]);
      const first = await h.manager.activate(key(1));
      expect([kind, first.ok]).toEqual([kind, kind === 'ok']);
      // The recovery counts at revision 6, the revision of the loss, whatever checkpoint it loads.
      if (kind === 'over')
        expect(await h.manager.activate(key(1))).toMatchObject({ reason: 'quarantined' });
    }
  });

  test('a new session past the budgets leaves no record to count', async () => {
    const h = harness();
    outcomes(h, []);
    h.hooks.launchOutcome = () => ({ kind: 'failed', reclaimed: true, overBudget: true });
    expect(await h.manager.activate(key(1))).toMatchObject({ reason: 'launch-failed' });
    expect(h.manager.inspect(S)).toBeNull();
    h.hooks.launchOutcome = () => ({ kind: 'launched', isolationVerified: true });
    expect((await h.manager.activate(key(1))).ok).toBe(true);
  });
});
