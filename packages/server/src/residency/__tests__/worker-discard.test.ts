/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Planned worker discards in the residency state machine (design section 6). A `planned` loss
// report from the isolation owner ends a sound resident worker without a loss: the active region
// stays, the session recovers, and the loss count toward quarantine does not change. A planned
// report during a flow, or for another launch, is never a discard. Trusted doubles only.
import { describe, expect, test } from 'bun:test';
import { harness, key } from './doubles.ts';

type H = ReturnType<typeof harness>;
const S = key(1).session;

async function resident(h: H) {
  const r = await h.manager.activate(key(1));
  if (!r.ok) throw new Error(r.reason);
  return r;
}

const report = (h: H, revision: number, planned?: boolean) =>
  h.manager.reportWorkerLost(S, {
    launch: h.hooks.launchOf(S),
    reclaimed: true,
    revision,
    ...(planned === undefined ? {} : { planned }),
  });

const counts = (h: H) => {
  const c = h.manager.counters();
  return { losses: c.workerLosses, discards: c.workerDiscards };
};

describe('a planned discard', () => {
  test('keeps the active region and never counts toward quarantine', async () => {
    const h = harness();
    await resident(h);
    for (let i = 0; i < 3; i++) {
      expect(await report(h, 5, true)).toMatchObject({ ok: true });
      expect(h.manager.inspect(S)).toMatchObject({
        phase: 'detached',
        holdsWorkerSlot: false,
        holdsActiveRegion: true,
      });
      expect(await h.manager.activate(key(1))).toMatchObject({
        ok: true,
        value: { mode: 'recover' },
      });
    }
    expect(counts(h)).toEqual({ losses: 0, discards: 3 });
    const steps = h.events.map((e) => e.step);
    expect(steps.filter((s) => s === 'worker-discarded').length).toBe(3);
    expect(steps).not.toContain('worker-lost');
  });

  test('changes neither the loss revision nor the loss count', async () => {
    const h = harness();
    await resident(h);
    await report(h, 5);
    await resident(h);
    // A discard reported at another revision must not reset the count of revision 5.
    await report(h, 6, true);
    await resident(h);
    await report(h, 5);
    expect(await h.manager.activate(key(1))).toMatchObject({ ok: false, reason: 'quarantined' });
    expect(counts(h)).toEqual({ losses: 2, discards: 1 });
    expect(h.manager.inspect(S)?.holdsActiveRegion).toBe(true);
  });

  test('control: unplanned and explicitly unplanned reports still quarantine', async () => {
    const h = harness();
    await resident(h);
    await report(h, 5, false);
    await resident(h);
    await report(h, 5);
    expect(await h.manager.activate(key(1))).toMatchObject({ ok: false, reason: 'quarantined' });
    expect(counts(h)).toEqual({ losses: 2, discards: 0 });
  });

  test('during a flow is a loss, not a discard', async () => {
    const h = harness();
    await resident(h);
    h.hooks.onCheckpoint = () => void report(h, 5, true);
    expect(await h.manager.evict(S)).toMatchObject({ ok: false, reason: 'worker-lost' });
    expect(counts(h)).toEqual({ losses: 1, discards: 0 });
  });

  test('for another launch changes nothing', async () => {
    const h = harness();
    await resident(h);
    const stale = await h.manager.reportWorkerLost(S, {
      launch: h.hooks.launchOf(S) + 1,
      reclaimed: true,
      revision: 5,
      planned: true,
    });
    expect(stale).toMatchObject({ ok: false, reason: 'stale-lease' });
    expect(counts(h)).toEqual({ losses: 0, discards: 0 });
    expect(h.manager.inspect(S)?.phase).toBe('resident');
  });
});
