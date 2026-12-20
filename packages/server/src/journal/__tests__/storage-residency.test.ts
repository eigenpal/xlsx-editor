/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The journal storage under the residency manager: the upload adopted as the first checkpoint, edits
// through scoped leases, eviction of the whole journal, restore without a scan, and a rebind after
// a worker loss. In-process hooks; no worker, process or transport.
import { describe, expect, test } from 'bun:test';
import type {
  CheckpointContext,
  CheckpointOutcome,
  HandoffOutcome,
  LaunchContext,
  LaunchOutcome,
  ResidencyHooks,
} from '../../residency/hooks.ts';
import { ResidencyManager } from '../../residency/manager.ts';
import type { StorageLedger } from '../../residency/storage-ledger.ts';
import { key } from '../../residency/__tests__/doubles.ts';
import { type JournalStorage, createJournalStorage, openJournalStorage } from '../storage.ts';
import { baseOf, collect, command, commandsOf, expectNoFailure } from './doubles.ts';
import { emptyLedger, init, limitsFor, PROFILE, UPLOAD } from './lease-fixture.ts';

const L = limitsFor();

class JournalHooks implements ResidencyHooks {
  storage: JournalStorage | null = null;
  readonly binds: string[] = [];
  adopted: string | null | undefined = undefined;
  lastLaunch = 0;
  readonly #ledger: StorageLedger;

  constructor(ledger: StorageLedger) {
    this.#ledger = ledger;
  }

  async launch_(c: LaunchContext): Promise<boolean> {
    if (c.mode === 'new') {
      const made = await createJournalStorage(this.#ledger, c.storage, L, init());
      if (!made.ok || c.adoptInput === undefined) return false;
      this.storage = made.storage;
      const outcome = await made.storage.checkpointOutcome(PROFILE.activeStorageBytes);
      this.adopted = await c.adoptInput(outcome);
      return this.adopted === null;
    }
    const storage = this.storage;
    if (storage === null) return false;
    const r =
      c.mode === 'restore' && c.checkpoint !== null
        ? await storage.rebindRestored(c.storage, c.checkpoint)
        : await storage.rebind(c.storage);
    this.binds.push(`${c.mode}:${r.ok ? 'ok' : r.reason}`);
    return r.ok;
  }

  async launch(c: LaunchContext): Promise<LaunchOutcome> {
    this.lastLaunch = c.launch;
    const ok = await this.launch_(c);
    // The hook lease is revoked when the hook settles.
    this.storage?.unbind();
    return ok ? { kind: 'launched', isolationVerified: true } : { kind: 'failed', reclaimed: true };
  }

  async checkpoint(c: CheckpointContext): Promise<CheckpointOutcome> {
    const storage = this.storage;
    if (storage === null || !(await storage.rebind(c.storage)).ok) return { kind: 'failed' };
    const out = await storage.checkpointOutcome(c.limitBytes);
    storage.unbind();
    return out;
  }

  async exit() {
    return { kind: 'reclaimed' } as const;
  }

  async handoff(): Promise<HandoffOutcome> {
    return { kind: 'handed-off' };
  }
}

function setup() {
  const f = emptyLedger();
  const hooks = new JournalHooks(f.ledger);
  const manager = new ResidencyManager({ profile: PROFILE, ledger: f.ledger, hooks, now: () => 0 });
  return { ...f, hooks, manager };
}

async function lease(h: ReturnType<typeof setup>) {
  const r = h.manager.openStorage(key(1).session);
  if (!r.ok) throw new Error(r.reason);
  const storage = h.hooks.storage as JournalStorage;
  expect((await storage.rebind(r.value)).ok).toBe(true);
  return { storage, access: r.value };
}

describe('journal storage under residency', () => {
  test('evicts the whole journal, restores it without a scan, and rebinds after a loss', async () => {
    const h = setup();
    const made = await h.manager.activate(key(1));
    expect(made).toMatchObject({ ok: true, value: { mode: 'new' } });
    expect(h.hooks.adopted).toBeNull();

    const first = await lease(h);
    for (let id = 1; id <= 3; id++) {
      expect((await first.storage.journal.commit(command(id, id + 1))).kind).toBe('durable');
    }
    const digest = first.storage.durableDigest();
    const bytes = first.storage.replayInfo().durableBytes;
    h.ledger.revoke(first.access);
    first.storage.unbind();

    // Eviction moves every frame, command and receipt to idle storage.
    expect(await h.manager.evict(key(1).session)).toMatchObject({ ok: true });
    expect(h.manager.inspect(key(1).session)?.phase).toBe('stored');
    expect(await first.storage.journal.commit(command(4, 5))).toEqual({
      kind: 'refused',
      reason: 'unbound',
    });

    // Restore: the same journal object binds the restored region with the record, no scan.
    const read = h.ledger.counters().bytesRead;
    const restored = await h.manager.activate(key(1));
    expect(restored).toMatchObject({ ok: true, value: { mode: 'restore' } });
    expect(h.hooks.binds).toEqual(['restore:ok']);
    // Residency reads the transfer back once; the journal adds only its two small reads.
    expect(h.ledger.counters().bytesRead - read).toBeLessThanOrEqual(2 * bytes + 136);
    const second = await lease(h);
    expect(second.storage.durableDigest()).toBe(digest);
    expect(await second.storage.journal.commit(command(3, 4))).toEqual({
      kind: 'duplicate',
      revision: 4,
    });
    expect((await second.storage.journal.commit(command(4, 5))).kind).toBe('durable');

    // A worker loss revokes every lease; the recover launch rebinds the same region.
    await h.manager.reportWorkerLost(key(1).session, {
      launch: h.hooks.lastLaunch,
      reclaimed: true,
    });
    expect(second.storage.bound).toBe(false);
    expect(await second.storage.journal.commit(command(5, 6))).toEqual({
      kind: 'refused',
      reason: 'unbound',
    });
    expect((await h.manager.activate(key(1))).ok).toBe(true);
    expect(h.hooks.binds).toEqual(['restore:ok', 'recover:ok']);
    const third = await lease(h);
    expect((await third.storage.journal.commit(command(5, 6))).kind).toBe('durable');
    const items = await collect(third.storage.journal);
    expectNoFailure(items);
    expect(baseOf(items)).toEqual(UPLOAD);
    expect(commandsOf(items).map((c) => c.requestId)).toEqual([1, 2, 3, 4, 5]);

    // A full reopen of the same region agrees with the object that never scanned.
    h.ledger.revoke(third.access);
    third.storage.unbind();
    const r = h.manager.openStorage(key(1).session);
    if (!r.ok) throw new Error(r.reason);
    const reopened = await openJournalStorage(h.ledger, r.value, L);
    if (!reopened.ok) throw new Error(reopened.reason);
    expect(reopened.storage.replayInfo()).toEqual(third.storage.replayInfo());
    expect(reopened.storage.durableDigest()).toBe(third.storage.durableDigest());
    // And the copy that never scanned is stale now.
    expect((await third.storage.rebind(r.value)).ok).toBe(false);
  });

  test('a restore record that does not name this journal is refused', async () => {
    const h = setup();
    expect((await h.manager.activate(key(1))).ok).toBe(true);
    const { storage, access } = await lease(h);
    const size = storage.replayInfo().durableBytes;
    const digest = storage.durableDigest() as string;
    const record = {
      revision: 1,
      replayBoundary: 1,
      extent: { offset: 0, length: size },
      sha256: digest,
    };
    const other = digest.replace(/^./, digest[0] === '0' ? '1' : '0');
    expect(await storage.rebindRestored(access, { ...record, sha256: other } as never)).toEqual({
      ok: false,
      reason: 'mismatch',
    });
    expect(
      await storage.rebindRestored(access, {
        ...record,
        extent: { offset: 0, length: size - 1 },
      } as never)
    ).toEqual({
      ok: false,
      reason: 'mismatch',
    });
    // The region was claimed since its reservation, so even the right record is refused here.
    expect(await storage.rebindRestored(access, record as never)).toEqual({
      ok: false,
      reason: 'stale',
    });
  });
});
