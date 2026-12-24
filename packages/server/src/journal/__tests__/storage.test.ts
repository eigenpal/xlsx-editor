/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The journal over residency leases: create from a guarded upload, the rolling digest, the whole
// journal checkpoint, rebind without a scan, the rebind rules, unknown outcomes and reopen,
// compaction, and replay metadata. A real ledger over the in-memory region store.
import { describe, expect, test } from 'bun:test';
import { HEAD_BYTES, TAIL_BYTES } from '../lease-region.ts';
import {
  compactStorage,
  createJournalStorage,
  openJournalStorage,
  storageLimits,
} from '../storage.ts';
import {
  baseOf,
  bytesOf,
  collect,
  command,
  commandsOf,
  digestOf,
  expectNoFailure,
  generation,
  stream,
  toyImage,
  toyVerifier,
} from './doubles.ts';
import {
  init,
  ledgerFixture,
  limitsFor,
  PROFILE,
  storageOf,
  UPLOAD,
  upload,
} from './lease-fixture.ts';

const L = limitsFor();

async function created() {
  const f = ledgerFixture();
  const first = f.lease();
  const storage = storageOf(await createJournalStorage(f.ledger, first, L, init()));
  return { ...f, first, storage };
}

/** The digest that residency reads back on its own. */
async function ledgerDigest(f: ReturnType<typeof ledgerFixture>, length: number) {
  const r = await f.ledger.digest(f.res, { offset: 0, length });
  if (!r.ok) throw new Error(r.reason);
  return r.value;
}

describe('create from a guarded upload', () => {
  test('streams the upload, starts at revision 1, and keeps the rolling digest exact', async () => {
    const f = await created();
    const info = f.storage.replayInfo();
    expect(info).toMatchObject({
      generation: Buffer.from(generation()).toString('hex'),
      revision: 1,
      writerToken: 1,
      base: { revision: 1, bodyBytes: UPLOAD.byteLength, origin: 'upload' },
      pending: null,
      replay: { commands: 0, bytes: 0 },
    });
    expect(info.generation).toMatch(/^[0-9a-f]{32}$/);
    expect(f.storage.durableDigest()).toBe(await ledgerDigest(f, info.durableBytes));
    for (let id = 1; id <= 3; id++) {
      expect((await f.storage.journal.commit(command(id, id + 1))).kind).toBe('durable');
      const bytes = f.storage.replayInfo().durableBytes;
      expect(f.storage.durableDigest()).toBe(await ledgerDigest(f, bytes));
    }
  });

  test('refuses an upload that would not fit the idle region before it reads it', async () => {
    const f = ledgerFixture();
    const big = stream(bytesOf(4000));
    const r = await createJournalStorage(f.ledger, f.lease(), L, {
      generation: generation(),
      writerToken: 1,
      upload: { declaredBytes: 4000, bytes: big.iterable },
    });
    expect(r).toEqual({ ok: false, reason: 'capacity' });
    expect(big.state.pieces).toBe(0);
    expect(f.ledger.used(f.res)).toBe(0);
  });

  test('an upload that ends at its deadline or with another length leaves the region empty', async () => {
    const f = ledgerFixture();
    const expired: AsyncIterable<Uint8Array> = {
      async *[Symbol.asyncIterator]() {
        yield bytesOf(600);
        throw new Error('upload deadline');
      },
    };
    for (const up of [
      { declaredBytes: 1500, bytes: expired },
      { declaredBytes: 1499, bytes: stream(UPLOAD).iterable },
    ]) {
      const lease = f.lease();
      const r = await createJournalStorage(f.ledger, lease, L, {
        generation: generation(),
        writerToken: 1,
        upload: up,
      });
      expect(r).toEqual({ ok: false, reason: 'source' });
      expect(lease.size).toBe(0);
      f.ledger.revoke(lease);
    }
  });

  test('refuses bad input and a region that is not empty', async () => {
    const f = await created();
    expect(await createJournalStorage(f.ledger, f.lease(), L, init())).toEqual({
      ok: false,
      reason: 'not-empty',
    });
    const g = ledgerFixture();
    const bad = { ...init(), generation: new Uint8Array(15) };
    expect((await createJournalStorage(g.ledger, g.lease(), L, bad)).ok).toBe(false);
    expect(storageLimits(512, 0)).toBeNull();
    expect(
      await createJournalStorage(g.ledger, g.lease(), { ...L, idleLimitBytes: -1 }, init())
    ).toEqual({
      ok: false,
      reason: 'limits',
    });
  });
});

describe('capacity includes the idle limit and the reserve', () => {
  test('commands stop at the idle limit; a fence still fits; the checkpoint fits idle storage', async () => {
    const f = await created();
    let id = 0;
    const payload = 'p'.repeat(300);
    while (f.storage.journal.admit(300) === 'ok') {
      id++;
      const r = await f.storage.journal.commit(command(id, id + 1, `${payload}${id}`));
      expect(r.kind).toBe('durable');
    }
    expect(id).toBeGreaterThan(0);
    expect(f.storage.journal.state.capacity).toBe(PROFILE.idleStorageBytes);
    expect((await f.storage.journal.fence(2)).kind).toBe('durable');
    const out = await f.storage.checkpointOutcome(PROFILE.idleStorageBytes);
    expect(out.kind).toBe('durable');
    if (out.kind === 'durable')
      expect(out.extent.length).toBeLessThanOrEqual(PROFILE.idleStorageBytes);
  });
});

describe('whole journal checkpoint', () => {
  test('names the whole durable extent with the digest residency reads back, and seals', async () => {
    const f = await created();
    await f.storage.journal.commit(command(1, 2));
    await f.storage.journal.commit(command(2, 2, 'noop'));
    const bytes = f.storage.replayInfo().durableBytes;
    const out = await f.storage.checkpointOutcome(PROFILE.idleStorageBytes);
    expect(out).toEqual({
      kind: 'durable',
      revision: 2,
      replayBoundary: 1,
      extent: { offset: 0, length: bytes },
      sha256: await ledgerDigest(f, bytes),
    });
    // No byte was written, and the receipts are all there.
    expect(f.ledger.used(f.res)).toBe(bytes);
    expect(f.storage.journal.lookup(1, digestOf('op-1'))).toEqual({
      kind: 'duplicate',
      revision: 2,
    });
    // Sealed until the next bind.
    expect(await f.storage.journal.commit(command(3, 3))).toEqual({
      kind: 'refused',
      reason: 'unbound',
    });
    expect(f.storage.journal.admit(10)).toBe('unbound');
    expect(f.ledger.used(f.res)).toBe(bytes);
    expect((await f.storage.rebind(f.first)).ok).toBe(true);
    expect((await f.storage.journal.commit(command(3, 3))).kind).toBe('durable');
  });

  test('fails when it is larger than the limit, unbound, or while a write runs', async () => {
    const f = await created();
    expect((await f.storage.checkpointOutcome(100)).kind).toBe('failed');
    const running = f.storage.journal.commit(command(1, 2));
    expect((await f.storage.checkpointOutcome(PROFILE.idleStorageBytes)).kind).toBe('failed');
    await running;
    f.storage.unbind();
    expect((await f.storage.checkpointOutcome(PROFILE.idleStorageBytes)).kind).toBe('failed');
  });
});

describe('rebind', () => {
  test('a new lease of the same region binds with two small reads and no scan', async () => {
    const f = await created();
    for (let id = 1; id <= 3; id++) await f.storage.journal.commit(command(id, id + 1));
    f.ledger.revoke(f.first);
    expect(f.storage.bound).toBe(false);
    expect(await f.storage.journal.commit(command(4, 5))).toEqual({
      kind: 'refused',
      reason: 'unbound',
    });
    const before = f.ledger.counters().bytesRead;
    const r = await f.storage.rebind(f.lease());
    expect(r.ok).toBe(true);
    expect(f.ledger.counters().bytesRead - before).toBe(HEAD_BYTES + TAIL_BYTES);
    expect((await f.storage.journal.commit(command(4, 5))).kind).toBe('durable');
    expect(f.storage.durableDigest()).toBe(
      await ledgerDigest(f, f.storage.replayInfo().durableBytes)
    );
  });

  test('a stale copy cannot use a fresh lease', async () => {
    const f = await created();
    await f.storage.journal.commit(command(1, 2));
    f.ledger.revoke(f.first);
    // A takeover by reopen makes the first copy stale, even before the new copy writes.
    const secondLease = f.lease();
    const second = storageOf(await openJournalStorage(f.ledger, secondLease, L));
    const fresh = f.lease();
    expect(await f.storage.rebind(fresh)).toEqual({ ok: false, reason: 'claimed' });
    second.unbind();
    f.ledger.revoke(secondLease);
    f.ledger.revoke(fresh);
    const later = f.lease();
    expect(await f.storage.rebind(later)).toEqual({ ok: false, reason: 'stale' });
    expect(await f.storage.journal.commit(command(2, 3))).toEqual({
      kind: 'refused',
      reason: 'unbound',
    });
    expect((await second.rebind(later)).ok).toBe(true);
    expect((await second.journal.commit(command(2, 3))).kind).toBe('durable');
    // A copy whose bytes are behind the region is refused as well.
    f.ledger.revoke(later);
    expect(await f.storage.rebind(f.lease())).toEqual({ ok: false, reason: 'mismatch' });
  });

  test('no overlapping access: a second writer is refused while a live lease holds the claim', async () => {
    const f = await created();
    const other = f.lease();
    expect(await openJournalStorage(f.ledger, other, L)).toEqual({ ok: false, reason: 'claimed' });
    expect(await other.append(new Uint8Array(4))).toEqual({ ok: false, reason: 'stale-lease' });
    expect((await f.storage.journal.commit(command(1, 2))).kind).toBe('durable');
  });

  test('refuses a lease of another region, a revoked lease, and a rebind while a write runs', async () => {
    const f = await created();
    const res2 = f.reserve(2);
    const otherStorage = storageOf(
      await createJournalStorage(f.ledger, f.lease(res2), L, init(1, bytesOf(1500, 12)))
    );
    expect(otherStorage.bound).toBe(true);
    f.ledger.revoke(f.first);
    expect(await f.storage.rebind(f.lease(res2))).toEqual({ ok: false, reason: 'mismatch' });
    const revoked = f.lease();
    f.ledger.revoke(revoked);
    expect(await f.storage.rebind(revoked)).toEqual({ ok: false, reason: 'revoked' });
    const lease = f.lease();
    expect((await f.storage.rebind(lease)).ok).toBe(true);
    const running = f.storage.journal.commit(command(1, 2));
    expect(await f.storage.rebind(lease)).toEqual({ ok: false, reason: 'busy' });
    expect((await running).kind).toBe('durable');
  });

  test('no old writer after a fence, across rebind and reopen', async () => {
    const f = await created();
    expect((await f.storage.journal.fence(2)).kind).toBe('durable');
    expect(await f.storage.journal.commit(command(1, 2, 'x', 1))).toEqual({
      kind: 'refused',
      reason: 'stale-writer',
    });
    f.ledger.revoke(f.first);
    const second = f.lease();
    expect((await f.storage.rebind(second)).ok).toBe(true);
    expect(await f.storage.journal.fence(2)).toEqual({ kind: 'refused', reason: 'stale-writer' });
    f.storage.unbind();
    f.ledger.revoke(second);
    const reopened = storageOf(await openJournalStorage(f.ledger, f.lease(), L));
    expect(reopened.replayInfo().writerToken).toBe(2);
    expect(await reopened.journal.commit(command(1, 2, 'x', 1))).toEqual({
      kind: 'refused',
      reason: 'stale-writer',
    });
  });
});

describe('unknown outcome and reopen', () => {
  test('a failed sync is unknown; reopen keeps the digest exact and the retry applies once', async () => {
    const f = await created();
    await f.storage.journal.commit(command(1, 2));
    const durable = f.storage.replayInfo().durableBytes;
    f.store.failNextSync = true;
    expect(await f.storage.journal.commit(command(2, 3))).toEqual({ kind: 'unknown' });
    expect(f.storage.journal.state.closed).toBe(true);
    // The writer rewind kept the lease, so the claim is still held until the owner revokes it.
    expect(f.first.revoked).toBe(false);
    expect(f.ledger.used(f.res)).toBe(durable);
    expect(await f.storage.rebind(f.lease())).toEqual({ ok: false, reason: 'closed' });
    expect(await openJournalStorage(f.ledger, f.lease(), L)).toEqual({
      ok: false,
      reason: 'claimed',
    });
    f.ledger.revoke(f.first);
    const reopened = storageOf(await openJournalStorage(f.ledger, f.lease(), L));
    expect(reopened.durableDigest()).toBe(await ledgerDigest(f, durable));
    expect(reopened.journal.lookup(1, digestOf('op-1'))).toEqual({
      kind: 'duplicate',
      revision: 2,
    });
    expect(reopened.journal.lookup(2, digestOf('op-2'))).toEqual({ kind: 'new' });
    expect((await reopened.journal.commit(command(2, 3))).kind).toBe('durable');
    expect(await reopened.journal.commit(command(2, 3))).toEqual({
      kind: 'duplicate',
      revision: 3,
    });
    expect(reopened.durableDigest()).toBe(
      await ledgerDigest(f, reopened.replayInfo().durableBytes)
    );
  });

  test('a failed write is unknown; the region keeps only durable bytes', async () => {
    const f = await created();
    const durable = f.storage.replayInfo().durableBytes;
    f.store.failWritesAfterBytes = f.store.writtenBytes + 10;
    expect(await f.storage.journal.commit(command(1, 2, 'y'.repeat(200)))).toEqual({
      kind: 'unknown',
    });
    f.store.failWritesAfterBytes = -1;
    f.ledger.revoke(f.first);
    const reopened = storageOf(await openJournalStorage(f.ledger, f.lease(), L));
    expect(reopened.replayInfo().durableBytes).toBe(durable);
    expect(reopened.replayInfo().revision).toBe(1);
  });
});

describe('replay, promotion and compaction through storage', () => {
  test('replay streams bounded pieces; metadata follows promotion; compaction keeps receipts', async () => {
    const f = await created();
    for (let id = 1; id <= 5; id++) await f.storage.journal.commit(command(id, id + 1));
    const image = await toyImage(f.storage.journal, 400);
    const cp = await f.storage.journal.checkpoint({
      revision: 6,
      declaredBytes: 400,
      bytes: stream(image, [150]).iterable,
    });
    expect(cp.kind).toBe('durable');
    await f.storage.journal.commit(command(6, 7));
    expect(f.storage.replayInfo()).toMatchObject({
      base: { revision: 1, origin: 'upload' },
      pending: { revision: 6, bodyBytes: 400 },
      replay: { commands: 6 },
    });
    expect(
      (await f.storage.journal.promote(f.storage.journal.state.sequence, toyVerifier())).kind
    ).toBe('durable');
    const info = f.storage.replayInfo();
    expect(info).toMatchObject({
      base: { revision: 6, bodyBytes: 400, origin: 'promoted' },
      pending: null,
      replay: { commands: 1 },
    });
    const items = await collect(f.storage.journal);
    expectNoFailure(items);
    expect(
      items.every((i) => i.kind !== 'base' || i.bytes.byteLength <= L.journal.chunkBytes)
    ).toBe(true);
    expect(baseOf(items)).toEqual(image);
    expect(commandsOf(items).map((c) => c.requestId)).toEqual([6]);
    expect(info.replay.bytes).toBeGreaterThan(0);
    expect(info.replay.bytes).toBeLessThan(info.durableBytes);

    const target = f.lease(f.reserve(2));
    const moved = storageOf(await compactStorage(f.storage, f.ledger, target, toyVerifier()));
    expect(moved.replayInfo()).toMatchObject({
      revision: 7,
      base: { revision: 6, origin: 'promoted' },
      replay: { commands: 1 },
    });
    expect(moved.replayInfo().durableBytes).toBeLessThan(info.durableBytes);
    expect(await moved.journal.commit(command(5, 6))).toEqual({ kind: 'duplicate', revision: 6 });
    expect(await moved.journal.commit(command(1, 2))).toEqual({
      kind: 'refused',
      reason: 'expired',
    });
    expect((await moved.journal.commit(command(7, 8))).kind).toBe('durable');
    expect(baseOf(await collect(moved.journal))).toEqual(image);
    // The source is retired.
    expect(f.storage.bound).toBe(false);
    expect(await f.storage.journal.commit(command(8, 9))).toEqual({
      kind: 'refused',
      reason: 'unbound',
    });
    expect(await f.storage.rebind(f.first)).toEqual({ ok: false, reason: 'closed' });
  });

  test('a compaction without a verifier is refused and keeps the source', async () => {
    const f = await created();
    await f.storage.journal.commit(command(1, 2));
    const target = f.lease(f.reserve(2));
    expect(await compactStorage(f.storage, f.ledger, target, undefined as never)).toEqual({
      ok: false,
      reason: 'invalid',
    });
    expect(f.storage.bound).toBe(true);
    const moved = storageOf(await compactStorage(f.storage, f.ledger, target, toyVerifier()));
    expect(await moved.journal.commit(command(1, 2))).toEqual({ kind: 'duplicate', revision: 2 });
  });

  test('a reopen of a compacted copy gives the same metadata and digest', async () => {
    const f = await created();
    await f.storage.journal.commit(command(1, 2));
    const res2 = f.reserve(2);
    const target = f.lease(res2);
    const moved = storageOf(await compactStorage(f.storage, f.ledger, target, toyVerifier()));
    const r2 = await f.ledger.digest(res2, { offset: 0, length: moved.replayInfo().durableBytes });
    expect(r2.ok ? r2.value : null).toBe(moved.durableDigest());
    moved.unbind();
    f.ledger.revoke(target);
    const again = storageOf(await openJournalStorage(f.ledger, f.lease(res2), L));
    expect(again.replayInfo()).toEqual(moved.replayInfo());
    expect(again.durableDigest()).toBe(moved.durableDigest());
    expect(await again.journal.commit(command(1, 2))).toEqual({ kind: 'duplicate', revision: 2 });
  });
});

describe('limits', () => {
  test('derive from the chunk and the idle size', () => {
    expect(storageLimits(512, 4096)?.idleLimitBytes).toBe(4096);
    expect(storageLimits(100, 4096)).toBeNull();
    expect(upload().declaredBytes).toBe(UPLOAD.byteLength);
  });
});

describe('reading the last revision for a save', () => {
  test('a writable journal answers only to the launch of its fence', async () => {
    const f = await created();
    expect([0, 1, 2].map((launch) => f.storage.readableBy(launch))).toEqual([false, true, false]);
    expect((await f.storage.journal.fence(2)).kind).toBe('durable');
    expect([1, 2, 3].map((launch) => f.storage.readableBy(launch))).toEqual([false, true, false]);
    // A checkpoint seals it for eviction, and a revoked lease proves nothing.
    expect((await f.storage.checkpointOutcome(PROFILE.idleStorageBytes)).kind).toBe('durable');
    expect(f.storage.readableBy(2)).toBe(false);
    expect((await f.storage.rebind(f.first)).ok).toBe(true);
    expect(f.storage.readableBy(2)).toBe(true);
    f.ledger.revoke(f.first);
    expect(f.storage.readableBy(2)).toBe(false);
  });

  test('a replay-only journal answers to a later launch, and accepts no write', async () => {
    const f = ledgerFixture();
    const first = f.lease();
    // Room for the open frame and the upload, and for no command after them.
    const probe = storageOf(await createJournalStorage(f.ledger, first, L, init()));
    const tight = limitsFor(probe.replayInfo().durableBytes + 8);
    f.ledger.revoke(first);
    probe.unbind();
    const lease = f.lease();
    const storage = storageOf(await openJournalStorage(f.ledger, lease, tight));
    expect(storage.readableBy(2)).toBe(false);
    expect(storage.keepForReplay()).toBe(true);
    const before = storage.replayInfo();
    expect([0, 1, 2, 3].map((launch) => storage.readableBy(launch))).toEqual([
      false,
      false,
      true,
      true,
    ]);
    expect(await storage.journal.fence(2)).toEqual({ kind: 'refused', reason: 'unbound' });
    expect(await storage.journal.commit(command(1, 2))).toEqual({
      kind: 'refused',
      reason: 'unbound',
    });
    expect(storage.replayInfo()).toEqual(before);
    f.ledger.revoke(lease);
    expect(storage.readableBy(2)).toBe(false);
  });
});
