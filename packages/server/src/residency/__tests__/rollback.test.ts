/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Checkpoint rollback (design section 6: "If compaction fails, retain the active slot and its full
// reservation"). A failed eviction must keep every byte written before the checkpoint and must not
// consume the region's capacity. Trusted doubles with a manual clock. No process starts.
import { describe, expect, test } from 'bun:test';
import { harness, key } from './doubles.ts';

type H = ReturnType<typeof harness>;

async function resident(h: H, n: number) {
  const r = await h.manager.activate(key(n));
  if (!r.ok) throw new Error(r.reason);
  return r;
}

describe('checkpoint rollback', () => {
  const activeBytes = (h: H, id: number) => {
    // The active region of a resident session in the tiny layout: regions 1 and 2.
    void id;
    return [1, 2].map((r) => {
      const region = h.store.layout.regions[r];
      return h.store.bytes.subarray(region.start, region.start + region.length);
    });
  };

  test('repeated sync failures consume no space; the next checkpoint fits', async () => {
    const h = harness();
    const id = key(1).session;
    await resident(h, 1);
    h.hooks.checkpointBytes = 1024;
    const sync = h.store.sync.bind(h.store);
    let failures = 4;
    let syncCalls = 0;
    h.store.sync = async () => {
      syncCalls++;
      if (failures-- > 0) throw new Error('synthetic sync refusal');
      await sync();
    };
    // Attempt 1 and 2: the hook sync fails, then the rollback sync fails too. Attempt 3 succeeds.
    const results = [];
    for (let i = 0; i < 5; i++) {
      const r = await h.manager.evict(id);
      results.push(r.ok ? 'ok' : r.reason);
      if (r.ok) break;
      const [a] = activeBytes(h, id);
      expect(a.subarray(0, 64).every((b) => b === 7)).toBe(true);
      expect(a.subarray(64).every((b) => b === 0)).toBe(true);
      const view = h.manager.openStorage(id);
      expect(view.ok && view.value.size).toBe(64);
    }
    expect(results).toEqual(['checkpoint-failed', 'checkpoint-failed', 'ok']);
    expect(h.manager.inspect(id)).toMatchObject({ phase: 'stored' });
    expect(syncCalls).toBeGreaterThan(4);
    expect(h.events.some((e) => e.step === 'checkpoint-rolled-back')).toBe(true);
    // The restore sees exactly the successful checkpoint.
    expect(await h.manager.activate(key(1))).toMatchObject({
      ok: true,
      value: { mode: 'restore' },
    });
    expect(h.hooks.restored?.length).toBe(1024);
  });

  test('without rollback five failed checkpoints of 1 KiB would fill the 4 KiB region; with it they do not', async () => {
    const h = harness();
    const id = key(1).session;
    await resident(h, 1);
    h.hooks.checkpointBytes = 1024;
    h.hooks.checkpointFilter = () => ({ kind: 'failed' });
    for (let i = 0; i < 5; i++) {
      expect(await h.manager.evict(id)).toMatchObject({ ok: false, reason: 'checkpoint-failed' });
    }
    h.hooks.checkpointFilter = (c) => c;
    expect(await h.manager.evict(id)).toMatchObject({ ok: true });
    expect(h.ledger.counters().rewinds).toBe(5);
  });

  test('an aborted transfer rolls back; the journal before the checkpoint is intact', async () => {
    const h = harness();
    const id = key(1).session;
    await resident(h, 1);
    const journal = h.manager.openStorage(id);
    if (!journal.ok) throw new Error('storage');
    await journal.value.append(new Uint8Array(40).fill(5));
    h.hooks.onCheckpoint = () => {
      h.store.failWritesAfterBytes = h.store.writtenBytes + 300 + 100;
    };
    expect(await h.manager.evict(id)).toMatchObject({ ok: false, reason: 'store-failed' });
    h.store.failWritesAfterBytes = -1;
    h.hooks.onCheckpoint = null;
    const [a] = activeBytes(h, id);
    expect(a.subarray(0, 64).every((b) => b === 7)).toBe(true);
    expect(a.subarray(64, 104).every((b) => b === 5)).toBe(true);
    const reopened = h.manager.openStorage(id);
    if (!reopened.ok) throw new Error('storage');
    expect(reopened.value.size).toBe(104);
    expect(journal.value.revoked).toBe(true);
    expect(await h.manager.evict(id)).toMatchObject({ ok: true });
  });

  test('an append in flight when eviction starts is kept, not rolled back', async () => {
    const h = harness();
    const id = key(1).session;
    await resident(h, 1);
    const journal = h.manager.openStorage(id);
    if (!journal.ok) throw new Error('storage');
    let open = () => {};
    h.store.writeDelay = new Promise<void>((resolve) => (open = resolve));
    const write = journal.value.append(new Uint8Array(16).fill(3));
    h.hooks.checkpointFilter = () => ({ kind: 'failed' });
    const evicted = h.manager.evict(id);
    h.store.writeDelay = null;
    open();
    expect(await write).toMatchObject({ ok: true, value: { offset: 64 } });
    expect(await evicted).toMatchObject({ ok: false, reason: 'checkpoint-failed' });
    const reopened = h.manager.openStorage(id);
    if (!reopened.ok) throw new Error('storage');
    expect(reopened.value.size).toBe(80);
    expect(await reopened.value.read(64, 16)).toEqual({
      ok: true,
      value: new Uint8Array(16).fill(3),
    });
  });

  test('a loss during the checkpoint rolls back before detaching; recovery, close and reclaim leave nothing', async () => {
    const h = harness();
    const id = key(1).session;
    await resident(h, 1);
    const launch = h.hooks.launchOf(id);
    h.hooks.checkpointBytes = 512;
    h.hooks.onCheckpoint = () => void h.manager.reportWorkerLost(id, { launch, reclaimed: false });
    expect(await h.manager.evict(id)).toMatchObject({ ok: false, reason: 'worker-lost' });
    const [a] = activeBytes(h, id);
    expect(a.subarray(64).every((b) => b === 0)).toBe(true);
    expect(await h.manager.confirmReclaimed(id, launch)).toMatchObject({ ok: true });
    h.hooks.onCheckpoint = null;
    expect(await h.manager.activate(key(1))).toMatchObject({
      ok: true,
      value: { mode: 'recover' },
    });
    const reopened = h.manager.openStorage(id);
    if (!reopened.ok) throw new Error('storage');
    expect(reopened.value.size).toBe(64);
    expect(await h.manager.close(id)).toMatchObject({ ok: true });
    expect(h.manager.counters()).toMatchObject({
      residentWorkers: 0,
      storage: { chargedBytes: 0 },
    });
    expect(h.store.bytes.every((b) => b === 0)).toBe(true);
  });
});
