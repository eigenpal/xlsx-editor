/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Residency state machine (design section 6; spec "Bounded resource use"; validation correctness
// case 9, scaled down to a 16 KiB layout). The hooks are trusted doubles with a manual clock. No
// process starts.
import { describe, expect, test } from 'bun:test';
import { harness, key, sha256 } from './doubles.ts';

type H = ReturnType<typeof harness>;

async function resident(h: H, n: number) {
  const r = await h.manager.activate(key(n));
  if (!r.ok) throw new Error(r.reason);
  return r;
}

async function stored(h: H, n: number) {
  await resident(h, n);
  const e = await h.manager.evict(key(n).session);
  if (!e.ok) throw new Error(e.reason);
}

const stepsOf = (h: H, action: number) =>
  h.events.filter((e) => e.action === action).map((e) => e.step);

describe('admission with idle workbooks', () => {
  test('four idle and two active sessions plus one save fit the storage limit; a seventh is refused', async () => {
    const h = harness();
    for (let n = 1; n <= 4; n++) await stored(h, n);
    await resident(h, 5);
    await resident(h, 6);
    const save = await h.manager.acquireSave(key(5).session, 4096);
    expect(save.ok).toBe(true);
    expect(h.ledger.chargedBytes()).toBe(h.profile.totalStorageBytes);
    const launches = h.hooks.count('launch');

    const seventh = await h.manager.activate(key(7));
    expect(seventh).toMatchObject({ ok: false, reason: 'capacity' });
    expect(h.hooks.count('launch')).toBe(launches);
    expect(h.manager.inspect(key(7).session)).toBeNull();
    for (let n = 1; n <= 4; n++) {
      expect(h.manager.inspect(key(n).session)).toMatchObject({
        phase: 'stored',
        hasCheckpoint: true,
      });
    }
    const c = h.manager.counters();
    expect(c.peakResidentWorkers).toBe(2);
    expect(c.storage.peakChargedBytes).toBe(h.profile.totalStorageBytes);
  });

  test('a second save waits until the first releases the slot', async () => {
    const h = harness();
    await resident(h, 1);
    await resident(h, 2);
    expect(await h.manager.acquireSave(key(1).session, 4097)).toMatchObject({
      ok: false,
      reason: 'save-too-large',
    });
    const first = await h.manager.acquireSave(key(1).session, 2048);
    if (!first.ok) throw new Error(first.reason);
    const order: string[] = [];
    const second = h.manager
      .acquireSave(key(2).session, 512)
      .then((r) => (order.push('second'), r));
    expect(h.manager.inspect(key(2).session)?.saving).toBe(true);
    await first.value.access.append(new Uint8Array(200).fill(4));
    order.push('first-release');
    expect(await first.value.release()).toMatchObject({ ok: true });
    expect(await first.value.release()).toMatchObject({ ok: false, reason: 'stale-lease' });
    const s = await second;
    expect(order).toEqual(['first-release', 'second']);
    expect(s.ok).toBe(true);
    expect(h.store.regionIsZero(0)).toBe(true);
    expect(h.manager.counters()).toMatchObject({
      savesGranted: 2,
      savesQueued: 1,
      savesReleased: 1,
    });
  });
});

describe('eviction with a durable handoff', () => {
  test('a third session evicts the least recently used idle worker in order', async () => {
    const h = harness();
    await resident(h, 1);
    h.clock.ms = 10;
    await resident(h, 2);
    h.clock.ms = 20;
    const third = await h.manager.activate(key(3));
    expect(third).toMatchObject({ ok: true, value: { mode: 'new' } });
    if (!third.ok) return;
    expect(stepsOf(h, third.action)).toEqual([
      'activate-begin',
      'evict-begin',
      'idle-reserved',
      'checkpoint-durable',
      'transfer-verified',
      'exit-requested',
      'worker-reclaimed',
      'active-released',
      'slot-released',
      'active-reserved',
      'slot-reserved',
      'launch-begin',
      'launched',
      'completed',
    ]);
    expect(h.hooks.calls.filter((c) => c.hook === 'exit')).toEqual([
      { hook: 'exit', session: key(1).session, reason: 'evict' },
    ]);
    expect(h.manager.inspect(key(1).session)).toMatchObject({
      phase: 'stored',
      holdsWorkerSlot: false,
    });
    expect(Math.max(...h.events.map((e) => e.residentWorkers))).toBe(2);
    expect(h.manager.counters().peakResidentWorkers).toBe(2);
  });

  test('a restored session sees the same checkpoint bytes and releases its idle region after launch', async () => {
    const h = harness();
    await stored(h, 1);
    const restore = await h.manager.activate(key(1));
    expect(restore).toMatchObject({ ok: true, value: { mode: 'restore' } });
    const expected = new Uint8Array(300).map((_, i) => (i * 31 + key(1).session) & 0xff);
    expect(h.hooks.restored).toEqual(expected);
    expect(sha256(h.hooks.restored as Uint8Array)).toBe(sha256(expected));
    expect(h.manager.inspect(key(1).session)).toMatchObject({
      phase: 'resident',
      holdsIdleRegion: false,
    });
    expect(h.ledger.chargedBytes()).toBe(4096);
  });

  test('pending work and pinned readers block eviction; then activation is refused without a launch', async () => {
    const h = harness();
    await resident(h, 1);
    await resident(h, 2);
    const work = h.manager.beginWork(key(1).session);
    const pin = h.manager.pin(key(2).session, 4);
    expect(work.ok && pin.ok).toBe(true);
    const launches = h.hooks.count('launch');
    expect(await h.manager.activate(key(3))).toMatchObject({ ok: false, reason: 'capacity' });
    expect(h.hooks.count('launch')).toBe(launches);
    expect(h.hooks.count('checkpoint')).toBe(0);
    expect(h.manager.counters().residentWorkers).toBe(2);
    if (work.ok) expect(work.value.release()).toMatchObject({ ok: true });
    if (work.ok) expect(work.value.release()).toMatchObject({ ok: false, reason: 'stale-lease' });
    expect(await h.manager.activate(key(3))).toMatchObject({ ok: true });
  });

  test('a compaction failure keeps the active region, the slot and every written byte', async () => {
    const h = harness();
    await resident(h, 1);
    const storage = h.manager.openStorage(key(1).session);
    if (!storage.ok) throw new Error(storage.reason);
    await storage.value.append(new Uint8Array(32).fill(8));
    h.hooks.onCheckpoint = () => {
      h.store.failWritesAfterBytes = h.store.writtenBytes + 300 + 100;
    };
    expect(await h.manager.evict(key(1).session)).toMatchObject({
      ok: false,
      reason: 'store-failed',
    });
    expect(storage.value.revoked).toBe(true);
    expect(h.manager.inspect(key(1).session)).toMatchObject({
      phase: 'resident',
      holdsWorkerSlot: true,
      holdsActiveRegion: true,
      holdsIdleRegion: false,
    });
    expect(h.ledger.chargedBytes()).toBe(4096);
    expect(h.hooks.count('exit')).toBe(0);
    h.store.failWritesAfterBytes = -1;
    h.hooks.onCheckpoint = null;
    expect(await h.manager.evict(key(1).session)).toMatchObject({ ok: true });
    expect(h.manager.counters()).toMatchObject({
      evictionsStarted: 2,
      evictionsCompleted: 1,
      evictionsFailed: 1,
    });
  });

  test('an unproven checkpoint is refused', async () => {
    const cases: [string, (h: H) => void, string][] = [
      [
        'wrong digest',
        (h) =>
          (h.hooks.checkpointFilter = (c) =>
            c.kind === 'durable' ? { ...c, sha256: '0'.repeat(64) } : c),
        'checkpoint-invalid',
      ],
      [
        'outside written bytes',
        (h) =>
          (h.hooks.checkpointFilter = (c) =>
            c.kind === 'durable' ? { ...c, extent: { offset: 300, length: 100 } } : c),
        'checkpoint-invalid',
      ],
      [
        'boundary after revision',
        (h) =>
          (h.hooks.checkpointFilter = (c) =>
            c.kind === 'durable' ? { ...c, replayBoundary: 9 } : c),
        'checkpoint-invalid',
      ],
      ['larger than idle', (h) => (h.hooks.checkpointBytes = 1100), 'checkpoint-too-large'],
      [
        'hook failed',
        (h) => (h.hooks.checkpointFilter = () => ({ kind: 'failed' })),
        'checkpoint-failed',
      ],
      [
        'hook threw',
        (h) =>
          (h.hooks.checkpointFilter = () => {
            throw new Error('x');
          }),
        'checkpoint-failed',
      ],
    ];
    for (const [, arrange, reason] of cases) {
      const h = harness();
      await resident(h, 1);
      arrange(h);
      expect(await h.manager.evict(key(1).session)).toMatchObject({ ok: false, reason });
      expect(h.manager.inspect(key(1).session)?.phase).toBe('resident');
      expect(h.ledger.chargedBytes()).toBe(4096);
    }
  });

  test('an unconfirmed exit keeps the slot until reclamation; no third worker starts', async () => {
    const h = harness();
    await resident(h, 1);
    await resident(h, 2);
    h.hooks.exitOutcome = () => ({ kind: 'unconfirmed' });
    expect(await h.manager.activate(key(3))).toMatchObject({ ok: false, reason: 'capacity' });
    expect(h.manager.inspect(key(1).session)).toMatchObject({
      phase: 'reclaiming',
      holdsWorkerSlot: true,
      holdsIdleRegion: true,
    });
    expect(h.manager.counters().residentWorkers).toBe(2);
    expect(h.hooks.count('launch')).toBe(2);
    expect(
      await h.manager.confirmReclaimed(key(1).session, h.hooks.launchOf(key(1).session))
    ).toMatchObject({ ok: true });
    expect(h.manager.inspect(key(1).session)).toMatchObject({
      phase: 'stored',
      holdsActiveRegion: false,
    });
    expect(await h.manager.activate(key(3))).toMatchObject({ ok: true, value: { mode: 'new' } });
  });
});

describe('launch and isolation', () => {
  test('an unverified isolation is stopped and refused', async () => {
    const h = harness();
    h.hooks.launchOutcome = () => ({ kind: 'launched', isolationVerified: false });
    expect(await h.manager.activate(key(1))).toMatchObject({
      ok: false,
      reason: 'isolation-unverified',
    });
    expect(h.hooks.calls.at(-1)).toEqual({
      hook: 'exit',
      session: key(1).session,
      reason: 'isolation-unverified',
    });
    expect(h.manager.inspect(key(1).session)).toBeNull();
    expect(h.manager.counters()).toMatchObject({
      residentWorkers: 0,
      storage: { chargedBytes: 0 },
    });
    expect(h.store.regionIsZero(1)).toBe(true);
  });

  test('a launch hook that throws keeps the slot until reclamation is confirmed', async () => {
    const h = harness();
    h.hooks.launchOutcome = () => {
      throw new Error('synthetic');
    };
    expect(await h.manager.activate(key(1))).toMatchObject({ ok: false, reason: 'launch-failed' });
    expect(h.manager.inspect(key(1).session)).toMatchObject({
      phase: 'reclaiming',
      holdsWorkerSlot: true,
    });
    expect(
      await h.manager.confirmReclaimed(key(1).session, h.hooks.launchOf(key(1).session))
    ).toMatchObject({ ok: true });
    expect(h.manager.inspect(key(1).session)).toBeNull();
    expect(h.manager.counters()).toMatchObject({ residentWorkers: 0, hookFailures: 1 });
  });

  test('a second activation of a new session while the first runs is busy', async () => {
    const h = harness();
    const first = h.manager.activate(key(1));
    expect(await h.manager.activate(key(1))).toMatchObject({ ok: false, reason: 'session-busy' });
    expect(await first).toMatchObject({ ok: true });
    expect(await h.manager.activate({ ...key(1), workbook: 1 })).toMatchObject({
      ok: false,
      reason: 'duplicate-session',
    });
    expect(await h.manager.activate({ ...key(1), session: 0 })).toMatchObject({
      ok: false,
      reason: 'invalid-argument',
    });
  });
});

describe('worker loss', () => {
  test('invalidates leases and the save, keeps the journal region and recovers', async () => {
    const h = harness();
    await resident(h, 1);
    const work = h.manager.beginWork(key(1).session);
    const save = await h.manager.acquireSave(key(1).session, 1024);
    if (!work.ok || !save.ok) throw new Error('setup');
    await save.value.access.append(new Uint8Array(10).fill(1));
    expect(
      await h.manager.reportWorkerLost(key(1).session, {
        launch: h.hooks.launchOf(key(1).session),
        reclaimed: true,
        revision: 5,
      })
    ).toMatchObject({ ok: true });
    expect(work.value.release()).toMatchObject({ ok: false, reason: 'stale-lease' });
    expect(await save.value.release()).toMatchObject({ ok: false, reason: 'stale-lease' });
    expect(h.store.regionIsZero(0)).toBe(true);
    expect(h.manager.inspect(key(1).session)).toMatchObject({
      phase: 'detached',
      holdsWorkerSlot: false,
      holdsActiveRegion: true,
    });
    expect(h.manager.beginWork(key(1).session)).toMatchObject({
      ok: false,
      reason: 'not-resident',
    });
    expect(await h.manager.activate(key(1))).toMatchObject({
      ok: true,
      value: { mode: 'recover' },
    });
    expect(h.hooks.calls.at(-1)).toMatchObject({ hook: 'launch', mode: 'recover' });
  });

  test('repeated loss at one revision quarantines the session', async () => {
    const h = harness();
    await resident(h, 1);
    await h.manager.reportWorkerLost(key(1).session, {
      launch: h.hooks.launchOf(key(1).session),
      reclaimed: true,
      revision: 5,
    });
    await h.manager.activate(key(1));
    await h.manager.reportWorkerLost(key(1).session, {
      launch: h.hooks.launchOf(key(1).session),
      reclaimed: true,
      revision: 5,
    });
    expect(await h.manager.activate(key(1))).toMatchObject({ ok: false, reason: 'quarantined' });
    expect(h.manager.inspect(key(1).session)?.holdsActiveRegion).toBe(true);
  });

  test('a loss during eviction before the copy keeps the session recoverable', async () => {
    const h = harness();
    await resident(h, 1);
    h.hooks.onCheckpoint = () =>
      void h.manager.reportWorkerLost(key(1).session, {
        launch: h.hooks.launchOf(key(1).session),
        reclaimed: true,
      });
    expect(await h.manager.evict(key(1).session)).toMatchObject({
      ok: false,
      reason: 'worker-lost',
    });
    expect(h.manager.inspect(key(1).session)).toMatchObject({
      phase: 'detached',
      holdsIdleRegion: false,
    });
    expect(h.manager.counters().residentWorkers).toBe(0);
  });
});

describe('sweep, expiry and close', () => {
  test('evicts after the idle timeout and expires after retention with a handoff', async () => {
    const h = harness();
    await resident(h, 1);
    h.clock.ms = 999;
    expect(await h.manager.sweep()).toEqual({ evicted: 0, expired: 0, failed: 0 });
    h.clock.ms = 1000;
    expect(await h.manager.sweep()).toEqual({ evicted: 1, expired: 0, failed: 0 });
    h.hooks.handoffOutcome = () => ({ kind: 'refused' });
    h.clock.ms = 6000;
    expect(await h.manager.sweep()).toEqual({ evicted: 0, expired: 0, failed: 1 });
    expect(h.manager.inspect(key(1).session)?.phase).toBe('stored');
    h.hooks.handoffOutcome = () => ({ kind: 'handed-off' });
    expect(await h.manager.sweep()).toEqual({ evicted: 0, expired: 1, failed: 0 });
    expect(h.manager.inspect(key(1).session)).toBeNull();
    expect(h.ledger.chargedBytes()).toBe(0);
  });

  test('close is refused while work is open and releases everything after', async () => {
    const h = harness();
    await resident(h, 1);
    const work = h.manager.beginWork(key(1).session);
    expect(await h.manager.close(key(1).session)).toMatchObject({
      ok: false,
      reason: 'session-busy',
    });
    if (work.ok) work.value.release();
    expect(await h.manager.close(key(1).session)).toMatchObject({ ok: true });
    expect(h.manager.counters()).toMatchObject({
      residentWorkers: 0,
      closes: 1,
      storage: { chargedBytes: 0 },
    });
  });

  test('100 open, evict, restore and close cycles leave nothing behind', async () => {
    const h = harness();
    for (let i = 0; i < 100; i++) {
      await stored(h, i);
      await resident(h, i);
      const lease = h.manager.pin(key(i).session, 2);
      if (lease.ok) lease.value.release();
      expect(await h.manager.close(key(i).session)).toMatchObject({ ok: true });
    }
    const c = h.manager.counters();
    expect(c).toMatchObject({ residentWorkers: 0, peakResidentWorkers: 1, closes: 100 });
    expect(c.storage).toMatchObject({ chargedBytes: 0, failedRegions: 0 });
    expect(Object.values(c.sessions).every((n) => n === 0)).toBe(true);
    expect(h.store.bytes.every((b) => b === 0)).toBe(true);
  });
});

describe('diagnostics', () => {
  test('a throwing event sink changes nothing and no identity leaves the owner', async () => {
    const h = harness();
    const other = harness();
    let calls = 0;
    const { ResidencyManager } = await import('../manager.ts');
    const m = new ResidencyManager({
      profile: other.profile,
      ledger: other.ledger,
      hooks: other.hooks,
      now: () => 0,
      onEvent: () => {
        calls++;
        throw new Error('blocked recorder');
      },
    });
    expect(await m.activate(key(1))).toMatchObject({ ok: true });
    expect(await m.activate(key(2))).toMatchObject({ ok: true });
    expect(await m.activate(key(3))).toMatchObject({ ok: true });
    expect(m.counters().diagnosticEvents).toBe(calls);
    expect(m.counters().diagnosticFailures).toBe(calls);

    await resident(h, 4);
    await h.manager.activate(key(5));
    expect(h.manager.counters().diagnosticEvents).toBe(h.events.length);
    expect(h.manager.counters().diagnosticFailures).toBe(0);
    const out = JSON.stringify([
      h.events,
      h.manager.counters(),
      m.counters(),
      h.manager.inspect(key(4).session),
    ]);
    for (const n of [1, 2, 3, 4, 5]) {
      for (const id of Object.values(key(n))) expect(out.includes(String(id))).toBe(false);
    }
  });
});

describe('review regressions', () => {
  test('two simultaneous activations with one slot: one launches, one gets a typed refusal, nothing leaks', async () => {
    const h = harness({ workerSlots: 1 });
    const both = await Promise.allSettled([h.manager.activate(key(1)), h.manager.activate(key(2))]);
    expect(both.every((r) => r.status === 'fulfilled')).toBe(true);
    const values = both.map((r) => (r.status === 'fulfilled' ? r.value : null));
    expect(values[0]).toMatchObject({ ok: true });
    expect(values[1]).toMatchObject({ ok: false, reason: 'capacity' });
    expect(h.manager.inspect(key(2).session)).toBeNull();
    expect(h.ledger.chargedBytes()).toBe(4096);
    expect(h.manager.counters()).toMatchObject({ residentWorkers: 1, peakResidentWorkers: 1 });
  });

  test('concurrent requests cannot create more records than regions', async () => {
    const h = harness();
    const all = Array.from({ length: 16 }, (_, i) => h.manager.activate(key(i + 1)));
    const live = Object.values(h.manager.counters().sessions).reduce((a, b) => a + b, 0);
    expect(live).toBeLessThanOrEqual(6);
    const settled = await Promise.allSettled(all);
    expect(settled.every((r) => r.status === 'fulfilled')).toBe(true);
    expect(h.manager.counters().residentWorkers).toBeLessThanOrEqual(2);
  });

  test('open storage handles per session are bounded', async () => {
    const h = harness();
    await resident(h, 1);
    const opened = Array.from({ length: 6 }, () => h.manager.openStorage(key(1).session));
    expect(opened.filter((r) => r.ok).length).toBe(h.profile.maxStorageHandles);
    expect(opened.at(-1)).toMatchObject({ ok: false, reason: 'work-limit' });
  });

  test('a loss is nonresident before its first await; recovery starts with no old work, pin or handle', async () => {
    const h = harness();
    await resident(h, 1);
    const id = key(1).session;
    const save = await h.manager.acquireSave(id, 12);
    const before = h.manager.openStorage(id);
    if (!save.ok || !before.ok) throw new Error('setup');
    await save.value.access.append(new Uint8Array(1));
    const loss = h.manager.reportWorkerLost(id, {
      launch: h.hooks.launchOf(id),
      reclaimed: true,
      revision: 7,
    });
    expect(h.manager.beginWork(id)).toMatchObject({ ok: false, reason: 'not-resident' });
    expect(h.manager.pin(id, 7)).toMatchObject({ ok: false, reason: 'not-resident' });
    expect(h.manager.openStorage(id)).toMatchObject({ ok: false, reason: 'not-resident' });
    expect(await h.manager.acquireSave(id, 12)).toMatchObject({
      ok: false,
      reason: 'not-resident',
    });
    expect(before.value.revoked).toBe(true);
    expect(await loss).toMatchObject({ ok: true });
    expect(h.manager.inspect(id)).toMatchObject({
      phase: 'detached',
      openWork: 0,
      pinnedRevisions: 0,
    });
    expect(await h.manager.activate(key(1))).toMatchObject({
      ok: true,
      value: { mode: 'recover' },
    });
    expect(h.manager.inspect(id)).toMatchObject({ openWork: 0, pinnedRevisions: 0, saving: false });
    expect(await before.value.append(new Uint8Array(1))).toEqual({
      ok: false,
      reason: 'handle-revoked',
    });
    expect(before.value.size).toBe(0);
  });

  test('a loss report for a session without a worker is refused', async () => {
    const h = harness();
    await stored(h, 1);
    expect(
      await h.manager.reportWorkerLost(key(1).session, {
        launch: h.hooks.launchOf(key(1).session),
        reclaimed: true,
      })
    ).toMatchObject({
      ok: false,
      reason: 'stale-lease',
    });
  });

  test('a profile that does not match the ledger is refused at construction', async () => {
    const h = harness();
    const { ResidencyManager } = await import('../manager.ts');
    const { tinyProfile } = await import('./doubles.ts');
    const make = (lower: Record<string, number>) => () =>
      new ResidencyManager({
        profile: tinyProfile(lower),
        ledger: h.ledger,
        hooks: h.hooks,
        now: () => 0,
      });
    expect(
      make({
        saveSlotBytes: 128,
        activeStorageBytes: 512,
        idleStorageBytes: 256,
        ioChunkBytes: 100,
      })
    ).toThrow(RangeError);
    expect(make({ ioChunkBytes: 128 })).toThrow(RangeError);
    expect(make({})).not.toThrow();
  });
});

describe('launch-bound loss and reentrancy', () => {
  async function withSink(
    sink: (
      m: import('../manager.ts').ResidencyManager,
      e: import('../manager.ts').ResidencyEvent
    ) => unknown
  ) {
    const h = harness();
    const { ResidencyManager } = await import('../manager.ts');
    const box: { m: InstanceType<typeof ResidencyManager> | null } = { m: null };
    box.m = new ResidencyManager({
      profile: h.profile,
      ledger: h.ledger,
      hooks: h.hooks,
      now: () => h.clock.ms,
      onEvent: (e) => sink(box.m as InstanceType<typeof ResidencyManager>, e) as void,
    });
    return { ...h, m: box.m };
  }

  test('an observer of the loss can change nothing and every access is already revoked', async () => {
    const seen: Record<string, unknown>[] = [];
    let saveAccess: import('../storage-ledger.ts').RegionAccess | null = null;
    let handle: import('../storage-ledger.ts').RegionAccess | null = null;
    const id = key(1).session;
    const h = await withSink((m, e) => {
      if (e.step !== 'worker-lost') return;
      seen.push({
        phase: m.inspect(id)?.phase,
        work: m.beginWork(id),
        storage: m.openStorage(id),
        pin: m.pin(id, 1),
        activate: null,
        saveRevoked: saveAccess?.revoked,
        handleRevoked: handle?.revoked,
      });
    });
    expect(await h.m.activate(key(1))).toMatchObject({ ok: true });
    const save = await h.m.acquireSave(id, 64);
    const opened = h.m.openStorage(id);
    if (!save.ok || !opened.ok) throw new Error('setup');
    saveAccess = save.value.access;
    handle = opened.value;
    expect(
      await h.m.reportWorkerLost(id, { launch: h.hooks.launchOf(id), reclaimed: true, revision: 1 })
    ).toMatchObject({ ok: true });
    expect(seen).toHaveLength(1);
    expect(seen[0]).toMatchObject({
      phase: 'reclaiming',
      work: { ok: false, reason: 'reentrant' },
      storage: { ok: false, reason: 'reentrant' },
      pin: { ok: false, reason: 'reentrant' },
      saveRevoked: true,
      handleRevoked: true,
    });
    expect(await saveAccess.append(new Uint8Array(1))).toEqual({
      ok: false,
      reason: 'handle-revoked',
    });
    expect(h.m.inspect(id)).toMatchObject({
      phase: 'detached',
      openWork: 0,
      pinnedRevisions: 0,
      saving: false,
    });
    expect(h.store.regionIsZero(0)).toBe(true);
  });

  test('an observer cannot activate, close or release during any event', async () => {
    // The calls start synchronously inside the event. After the sink returns, a caller is ordinary.
    let pending: Promise<unknown>[] = [];
    let delivered = 0;
    const h = await withSink((m, e) => {
      delivered++;
      if (e.step === 'launch-begin' && pending.length === 0) {
        pending = [m.activate(key(2)), m.close(key(1).session), m.sweep()];
      }
    });
    expect(await h.m.activate(key(1))).toMatchObject({ ok: true });
    const tries = await Promise.all(pending);
    expect(tries[0]).toMatchObject({ ok: false, reason: 'reentrant' });
    expect(tries[1]).toMatchObject({ ok: false, reason: 'reentrant' });
    expect(tries[2]).toEqual({ evicted: 0, expired: 0, failed: 0 });
    expect(h.m.inspect(key(2).session)).toBeNull();
    expect(h.m.counters().refusals.reentrant).toBe(3);
    expect(h.m.counters().diagnosticEvents).toBe(delivered);
  });

  test('a rejected asynchronous sink is counted, not left unhandled', async () => {
    const h = await withSink(() => Promise.reject(new Error('synthetic')));
    expect(await h.m.activate(key(1))).toMatchObject({ ok: true });
    await new Promise((r) => setTimeout(r, 0));
    expect(h.m.counters().diagnosticFailures).toBe(h.m.counters().diagnosticEvents);
    expect(h.m.counters().diagnosticFailures).toBeGreaterThan(0);
  });

  test('a late duplicate loss from an earlier launch cannot detach the recovered worker', async () => {
    const h = harness();
    const id = key(1).session;
    await resident(h, 1);
    const first = h.hooks.launchOf(id);
    expect(
      await h.manager.reportWorkerLost(id, { launch: first, reclaimed: true, revision: 1 })
    ).toMatchObject({ ok: true });
    expect(await h.manager.activate(key(1))).toMatchObject({
      ok: true,
      value: { mode: 'recover' },
    });
    const second = h.hooks.launchOf(id);
    expect(second).toBeGreaterThan(first);
    const before = h.manager.counters();
    expect(
      await h.manager.reportWorkerLost(id, { launch: first, reclaimed: true, revision: 1 })
    ).toMatchObject({
      ok: false,
      reason: 'stale-lease',
    });
    expect(await h.manager.confirmReclaimed(id, first)).toMatchObject({
      ok: false,
      reason: 'stale-lease',
    });
    expect(await h.manager.reportWorkerLost(id, { launch: 'x', reclaimed: true })).toMatchObject({
      ok: false,
      reason: 'invalid-argument',
    });
    expect(h.manager.inspect(id)).toMatchObject({ phase: 'resident', holdsWorkerSlot: true });
    expect(h.manager.counters()).toMatchObject({
      workerLosses: before.workerLosses,
      residentWorkers: 1,
    });
    expect(h.manager.beginWork(id)).toMatchObject({ ok: true });
  });

  test('a delayed reclamation applies once to its own launch, never after takeover', async () => {
    const h = harness();
    const id = key(1).session;
    await resident(h, 1);
    const first = h.hooks.launchOf(id);
    h.hooks.exitOutcome = () => ({ kind: 'unconfirmed' });
    expect(await h.manager.evict(id)).toMatchObject({ ok: false, reason: 'exit-unconfirmed' });
    expect(await h.manager.reportWorkerLost(id, { launch: first, reclaimed: true })).toMatchObject({
      ok: false,
      reason: 'stale-lease',
    });
    expect(await h.manager.confirmReclaimed(id, first + 1)).toMatchObject({
      ok: false,
      reason: 'stale-lease',
    });
    expect(h.manager.inspect(id)).toMatchObject({ phase: 'reclaiming', holdsWorkerSlot: true });
    expect(await h.manager.confirmReclaimed(id, first)).toMatchObject({ ok: true });
    h.hooks.exitOutcome = () => ({ kind: 'reclaimed' });
    expect(await h.manager.activate(key(1))).toMatchObject({
      ok: true,
      value: { mode: 'restore' },
    });
    expect(await h.manager.confirmReclaimed(id, first)).toMatchObject({
      ok: false,
      reason: 'stale-lease',
    });
    expect(await h.manager.reportWorkerLost(id, { launch: first, reclaimed: true })).toMatchObject({
      ok: false,
      reason: 'stale-lease',
    });
    expect(h.manager.inspect(id)).toMatchObject({ phase: 'resident', holdsWorkerSlot: true });
    expect(h.manager.counters().residentWorkers).toBe(1);
  });

  test('a closed session identity can be reused; old reports and leases stay stale', async () => {
    const h = harness();
    const id = key(1).session;
    await resident(h, 1);
    const oldLaunch = h.hooks.launchOf(id);
    const oldPin = h.manager.pin(id, 3);
    if (!oldPin.ok) throw new Error('pin');
    oldPin.value.release();
    const oldWork = h.manager.beginWork(id);
    if (!oldWork.ok) throw new Error('work');
    oldWork.value.release();
    const oldSave = await h.manager.acquireSave(id, 16);
    if (!oldSave.ok) throw new Error('save');
    expect(await oldSave.value.release()).toMatchObject({ ok: true });
    expect(await h.manager.close(id)).toMatchObject({ ok: true });
    expect(await h.manager.activate(key(1))).toMatchObject({ ok: true, value: { mode: 'new' } });
    expect(h.hooks.launchOf(id)).not.toBe(oldLaunch);
    expect(
      await h.manager.reportWorkerLost(id, { launch: oldLaunch, reclaimed: true })
    ).toMatchObject({ ok: false, reason: 'stale-lease' });
    expect(await h.manager.confirmReclaimed(id, oldLaunch)).toMatchObject({
      ok: false,
      reason: 'stale-lease',
    });
    expect(oldWork.value.release()).toMatchObject({ ok: false, reason: 'stale-lease' });
    expect(await oldSave.value.release()).toMatchObject({ ok: false, reason: 'stale-lease' });
    expect(h.manager.inspect(id)).toMatchObject({
      phase: 'resident',
      openWork: 0,
      pinnedRevisions: 0,
    });
  });
});

describe('unconfirmed reclamation is bound to its launch', () => {
  const lost = (h: H, id: number, launch: number, reclaimed: boolean) =>
    h.manager.reportWorkerLost(id, { launch, reclaimed, revision: 2 });

  test('a resident loss without reclamation keeps the slot until its own launch confirms', async () => {
    const h = harness();
    const id = key(1).session;
    await resident(h, 1);
    const launch = h.hooks.launchOf(id);
    expect(await lost(h, id, launch, false)).toMatchObject({ ok: true });
    expect(h.manager.inspect(id)).toMatchObject({ phase: 'reclaiming', holdsWorkerSlot: true });
    expect(await lost(h, id, launch, true)).toMatchObject({ ok: false, reason: 'stale-lease' });
    expect(await h.manager.confirmReclaimed(id, launch + 1)).toMatchObject({
      ok: false,
      reason: 'stale-lease',
    });
    expect(await h.manager.activate(key(1))).toMatchObject({ ok: false, reason: 'session-busy' });
    expect(h.manager.counters().residentWorkers).toBe(1);
    expect(await h.manager.confirmReclaimed(id, launch)).toMatchObject({ ok: true });
    expect(h.manager.inspect(id)).toMatchObject({
      phase: 'detached',
      holdsWorkerSlot: false,
      holdsActiveRegion: true,
    });
    expect(await h.manager.confirmReclaimed(id, launch)).toMatchObject({
      ok: false,
      reason: 'stale-lease',
    });
    expect(await h.manager.activate(key(1))).toMatchObject({
      ok: true,
      value: { mode: 'recover' },
    });
    expect(await h.manager.confirmReclaimed(id, launch)).toMatchObject({
      ok: false,
      reason: 'stale-lease',
    });
    expect(await lost(h, id, launch, true)).toMatchObject({ ok: false, reason: 'stale-lease' });
    expect(h.manager.inspect(id)).toMatchObject({ phase: 'resident', holdsWorkerSlot: true });
    expect(h.manager.counters()).toMatchObject({ residentWorkers: 1, workerLosses: 1 });
  });

  test('a confirm during the save cleanup is refused; the confirm after it applies', async () => {
    const h = harness();
    const id = key(1).session;
    await resident(h, 1);
    const launch = h.hooks.launchOf(id);
    const save = await h.manager.acquireSave(id, 32);
    if (!save.ok) throw new Error('save');
    await save.value.access.append(new Uint8Array(4).fill(1));
    let open = () => {};
    h.store.writeDelay = null;
    const zero = h.store.zero.bind(h.store);
    const gate = new Promise<void>((r) => (open = r));
    h.store.zero = async (region, length) => {
      await gate;
      return zero(region, length);
    };
    const loss = lost(h, id, launch, false);
    expect(save.value.access.revoked).toBe(true);
    expect(await h.manager.confirmReclaimed(id, launch)).toMatchObject({
      ok: false,
      reason: 'stale-lease',
    });
    open();
    expect(await loss).toMatchObject({ ok: true });
    expect(h.store.regionIsZero(0)).toBe(true);
    expect(await h.manager.confirmReclaimed(id, launch)).toMatchObject({ ok: true });
    expect(h.manager.inspect(id)).toMatchObject({ phase: 'detached', saving: false });
  });

  test('a loss without reclamation during eviction, launch or isolation refusal stays confirmable', async () => {
    // During eviction: the checkpoint hook observes the loss.
    {
      const h = harness();
      const id = key(1).session;
      await resident(h, 1);
      const launch = h.hooks.launchOf(id);
      h.hooks.onCheckpoint = () => void lost(h, id, launch, false);
      expect(await h.manager.evict(id)).toMatchObject({ ok: false, reason: 'worker-lost' });
      expect(h.manager.inspect(id)).toMatchObject({ phase: 'reclaiming', holdsIdleRegion: false });
      expect(await h.manager.confirmReclaimed(id, launch)).toMatchObject({ ok: true });
      expect(h.manager.inspect(id)).toMatchObject({ phase: 'detached', holdsWorkerSlot: false });
    }
    // During a recovery launch: the launch hook reports a loss of the new launch.
    {
      const h = harness();
      const id = key(1).session;
      await resident(h, 1);
      await lost(h, id, h.hooks.launchOf(id), true);
      h.hooks.launchOutcome = () => {
        void lost(h, id, h.hooks.launchOf(id), false);
        return { kind: 'launched', isolationVerified: true };
      };
      expect(await h.manager.activate(key(1))).toMatchObject({ ok: false, reason: 'worker-lost' });
      const second = h.hooks.launchOf(id);
      expect(h.manager.inspect(id)).toMatchObject({ phase: 'reclaiming', holdsWorkerSlot: true });
      expect(await h.manager.confirmReclaimed(id, second)).toMatchObject({ ok: true });
      expect(h.manager.inspect(id)).toMatchObject({ phase: 'detached', holdsActiveRegion: true });
    }
    // Isolation refused and the exit is not confirmed: the new session is removed after confirm.
    {
      const h = harness();
      const id = key(1).session;
      h.hooks.launchOutcome = () => ({ kind: 'launched', isolationVerified: false });
      h.hooks.exitOutcome = () => ({ kind: 'unconfirmed' });
      expect(await h.manager.activate(key(1))).toMatchObject({
        ok: false,
        reason: 'isolation-unverified',
      });
      expect(await h.manager.confirmReclaimed(id, h.hooks.launchOf(id))).toMatchObject({
        ok: true,
      });
      expect(h.manager.inspect(id)).toBeNull();
      expect(h.manager.counters()).toMatchObject({
        residentWorkers: 0,
        storage: { chargedBytes: 0 },
      });
    }
  });

  test('an unconfirmed close is confirmed once; the identity can then be reused', async () => {
    const h = harness();
    const id = key(1).session;
    await resident(h, 1);
    const launch = h.hooks.launchOf(id);
    h.hooks.exitOutcome = () => ({ kind: 'unconfirmed' });
    expect(await h.manager.close(id)).toMatchObject({ ok: false, reason: 'exit-unconfirmed' });
    expect(await lost(h, id, launch, true)).toMatchObject({ ok: false, reason: 'stale-lease' });
    expect(await h.manager.confirmReclaimed(id, launch)).toMatchObject({ ok: true });
    expect(h.manager.inspect(id)).toBeNull();
    h.hooks.exitOutcome = () => ({ kind: 'reclaimed' });
    expect(await h.manager.activate(key(1))).toMatchObject({ ok: true, value: { mode: 'new' } });
    expect(await h.manager.confirmReclaimed(id, launch)).toMatchObject({
      ok: false,
      reason: 'stale-lease',
    });
    expect(h.manager.counters()).toMatchObject({
      residentWorkers: 1,
      storage: { chargedBytes: 4096 },
    });
  });
});
