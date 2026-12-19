/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Residency profile, fixed regions, ledger and save slot (design section 6, "Storage"). Synthetic
// bytes only. The file cases use one 16 KiB scratch file in a fresh temporary directory.
import { afterEach, describe, expect, test } from 'bun:test';
import { mkdtemp, readFile, rm, stat, symlink, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { DESIGN_RESIDENCY_PROFILE, regionBytes, resolveResidencyProfile } from '../limits.ts';
import { FileRegionStore, layoutFor } from '../region-store.ts';
import { SaveSlot } from '../save-slot.ts';
import { StorageLedger } from '../storage-ledger.ts';
import { MemoryRegionStore, sha256, tinyProfile } from './doubles.ts';

const GiB = 1024 ** 3;

describe('residency profile', () => {
  test('the design layout fills the 4 GiB storage limit exactly', () => {
    const r = resolveResidencyProfile();
    expect(r.ok).toBe(true);
    if (!r.ok) return;
    expect(regionBytes(r.profile)).toBe(4 * GiB);
    expect(layoutFor(r.profile).totalBytes).toBe(4 * GiB);
    expect(r.profile.workerSlots).toBe(2);
    expect(r.profile.idleWorkerTimeoutMs).toBe(300_000);
  });

  test('trusted configuration can only lower a limit', () => {
    expect(resolveResidencyProfile({ workerSlots: 3 })).toEqual({
      ok: false,
      reason: 'profile-raises-limit',
      field: 'workerSlots',
    });
    expect(resolveResidencyProfile({ workerSlots: 0 })).toMatchObject({
      ok: false,
      reason: 'invalid-profile',
    });
    expect(resolveResidencyProfile({ workerSlots: 1.5 })).toMatchObject({
      ok: false,
      reason: 'invalid-profile',
    });
    expect(resolveResidencyProfile({ workerSlot: 1 })).toMatchObject({
      ok: false,
      field: 'workerSlot',
    });
    expect(resolveResidencyProfile({ workerSlots: 1 })).toMatchObject({
      ok: true,
      profile: { workerSlots: 1 },
    });
  });

  test('a layout that does not fit is refused, not shrunk', () => {
    expect(resolveResidencyProfile({}, { storageBytes: 4 * GiB - 1 })).toEqual({
      ok: false,
      reason: 'invalid-profile',
      field: 'storage',
    });
    expect(resolveResidencyProfile({ totalStorageBytes: 3 * GiB })).toMatchObject({
      ok: false,
      field: 'storage',
    });
    expect(resolveResidencyProfile({ activeStorageBytes: 128 * 1024 * 1024 })).toMatchObject({
      ok: false,
      field: 'idleStorageBytes',
    });
    expect(DESIGN_RESIDENCY_PROFILE.totalStorageBytes).toBe(4 * GiB);
  });
});

describe('file region store', () => {
  let dir = '';
  afterEach(async () => {
    if (dir !== '') await rm(dir, { recursive: true, force: true });
    dir = '';
  });

  test('preallocates once, writes inside regions only and keeps its length', async () => {
    dir = await mkdtemp(join(tmpdir(), 'residency-'));
    const profile = tinyProfile();
    const layout = layoutFor(profile);
    const path = join(dir, 'regions.bin');
    const store = await FileRegionStore.create(path, layout, profile.ioChunkBytes);
    expect((await stat(path)).mode & 0o777).toBe(0o600);
    const first = await store.check();
    expect(first.sizeBytes).toBe(16384);
    expect(first.allocatedBytes).toBeGreaterThanOrEqual(16384);

    const ledger = new StorageLedger(store, profile.ioChunkBytes);
    const idle = ledger.reserve('idle', 5);
    const next = ledger.reserve('idle', 6);
    expect(idle).not.toBeNull();
    expect(next).not.toBeNull();
    if (idle === null || next === null) return;
    const a = ledger.access(idle);
    const b = ledger.access(next);
    expect(await b?.append(new Uint8Array(4).fill(9))).toMatchObject({ ok: true });
    for (let i = 0; i < 4; i++)
      expect(await a?.append(new Uint8Array(256).fill(1))).toMatchObject({ ok: true });
    // The region is full: the next byte is refused before any write.
    expect(await a?.append(new Uint8Array(1))).toEqual({ ok: false, reason: 'region-full' });
    // The store refuses an out-of-region write by itself, without the ledger.
    await expect(store.write(idle.region, 1024, new Uint8Array(1))).rejects.toThrow(RangeError);
    expect(await b?.read(0, 4)).toEqual({ ok: true, value: new Uint8Array(4).fill(9) });

    expect(await ledger.release(idle)).toEqual({ ok: true, value: undefined });
    expect(a?.revoked).toBe(true);
    const raw = await readFile(path);
    const r = layout.regions[idle.region];
    expect(raw.subarray(r.start, r.start + r.length).every((x) => x === 0)).toBe(true);
    const after = await store.check();
    expect(after.sizeUnchanged).toBe(true);
    expect(after.allocationUnchanged).toBe(true);
    await store.dispose();
    await store.dispose();
    await expect(stat(path)).rejects.toThrow();
  });

  test('refuses an existing path and a symbolic link', async () => {
    dir = await mkdtemp(join(tmpdir(), 'residency-'));
    const layout = layoutFor(tinyProfile());
    const existing = join(dir, 'existing.bin');
    await writeFile(existing, 'x');
    await expect(FileRegionStore.create(existing, layout, 256)).rejects.toThrow();
    expect(await readFile(existing, 'utf8')).toBe('x');
    const link = join(dir, 'link.bin');
    await symlink(join(dir, 'target.bin'), link);
    await expect(FileRegionStore.create(link, layout, 256)).rejects.toThrow();
    await expect(stat(join(dir, 'target.bin'))).rejects.toThrow();
  });
});

describe('storage ledger', () => {
  const setup = () => {
    const profile = tinyProfile();
    const store = new MemoryRegionStore(layoutFor(profile));
    return { store, ledger: new StorageLedger(store, profile.ioChunkBytes) };
  };

  test('reserves by kind, charges whole regions and refuses stale authority', async () => {
    const { ledger } = setup();
    expect(ledger.free('active')).toBe(2);
    const a = ledger.reserve('active', 1);
    if (a === null) throw new Error('reserve');
    expect(ledger.chargedBytes()).toBe(4096);
    expect(ledger.access({ ...a, owner: 2 })).toBeNull();
    expect(ledger.access({ ...a, generation: a.generation + 1 })).toBeNull();
    expect(ledger.reserve('active', 2)).not.toBeNull();
    expect(ledger.reserve('active', 3)).toBeNull();
    const h = ledger.access(a);
    expect(await h?.append(new Uint8Array(257))).toEqual({ ok: false, reason: 'chunk-too-large' });
    expect(await h?.read(0, 1)).toEqual({ ok: false, reason: 'read-outside-region' });
    expect(await ledger.release({ ...a, owner: 2 })).toEqual({ ok: false, reason: 'stale-lease' });
  });

  test('a stale handle never sees or touches a later reservation of the same region', async () => {
    const { ledger } = setup();
    const first = ledger.reserve('idle', 1);
    if (first === null) throw new Error('reserve');
    const old = ledger.access(first);
    await old?.append(new Uint8Array(5));
    await ledger.release(first);
    // The same owner reserves the same region again.
    const again = ledger.reserve('idle', 1);
    expect(again?.region).toBe(first.region);
    if (again === null) return;
    const fresh = ledger.access(again);
    await fresh?.append(new Uint8Array(30));
    expect(old?.revoked).toBe(true);
    expect(old?.size).toBe(0);
    expect(await old?.append(new Uint8Array(1))).toEqual({ ok: false, reason: 'handle-revoked' });
    expect(await old?.read(0, 1)).toEqual({ ok: false, reason: 'handle-revoked' });
    expect(await ledger.release(first)).toEqual({ ok: false, reason: 'stale-lease' });
    expect(fresh?.size).toBe(30);
  });

  test('release waits for a write in flight, then zeroes the region', async () => {
    const { store, ledger } = setup();
    const r = ledger.reserve('idle', 1);
    if (r === null) throw new Error('reserve');
    const h = ledger.access(r);
    let open = () => {};
    store.writeDelay = new Promise<void>((resolve) => (open = resolve));
    const write = h?.append(new Uint8Array(16).fill(5));
    const release = ledger.release(r);
    open();
    store.writeDelay = null;
    expect(await write).toMatchObject({ ok: true });
    expect(await release).toMatchObject({ ok: true });
    expect(store.regionIsZero(r.region)).toBe(true);
    expect(await h?.append(new Uint8Array(1))).toEqual({ ok: false, reason: 'handle-revoked' });
  });

  test('a transfer pins both regions: a release of its target waits and the next owner keeps its bytes', async () => {
    const { store, ledger } = setup();
    const from = ledger.reserve('active', 1);
    const to = ledger.reserve('idle', 1);
    if (from === null || to === null) throw new Error('reserve');
    await ledger.access(from)?.append(Uint8Array.of(7, 7, 7));
    let open = () => {};
    const gate = new Promise<void>((resolve) => (open = resolve));
    const read = store.read.bind(store);
    store.read = async (region, offset, into) => {
      if (region === from.region) await gate;
      return read(region, offset, into);
    };
    const pending = ledger.transfer(from, to, { offset: 0, length: 3 });
    const ending = ledger.release(to);
    await Promise.resolve();
    // The target is pinned: it stays charged and cannot be reserved by anyone else yet.
    expect(ledger.free('idle')).toBe(3);
    const other = [2, 3, 4].map((o) => ledger.reserve('idle', o));
    expect(other.every((x) => x !== null && x.region !== to.region)).toBe(true);
    open();
    expect(await pending).toEqual({ ok: false, reason: 'stale-lease' });
    expect(await ending).toMatchObject({ ok: true });
    expect(store.regionIsZero(to.region)).toBe(true);
    const next = ledger.reserve('idle', 9);
    expect(next?.region).toBe(to.region);
    if (next === null) return;
    const b = ledger.access(next);
    await b?.append(Uint8Array.of(8, 8, 8));
    expect(await b?.read(0, 3)).toEqual({ ok: true, value: Uint8Array.of(8, 8, 8) });
    expect(b?.size).toBe(3);
    expect(ledger.counters().staleOperations).toBe(1);
  });

  test('a release of the source during verification stops the transfer', async () => {
    const { store, ledger } = setup();
    const from = ledger.reserve('active', 1);
    const to = ledger.reserve('idle', 1);
    if (from === null || to === null) throw new Error('reserve');
    await ledger.access(from)?.append(Uint8Array.of(1, 2, 3));
    let open = () => {};
    const gate = new Promise<void>((resolve) => (open = resolve));
    const read = store.read.bind(store);
    store.read = async (region, offset, into) => {
      if (region === to.region) await gate;
      return read(region, offset, into);
    };
    const pending = ledger.transfer(from, to, { offset: 0, length: 3 });
    for (let i = 0; i < 5; i++) await Promise.resolve();
    const ending = ledger.release(from);
    open();
    expect(await pending).toEqual({ ok: false, reason: 'stale-lease' });
    expect(await ending).toMatchObject({ ok: true });
    expect(store.regionIsZero(from.region)).toBe(true);
  });

  test('a verified transfer keeps both regions charged; a failed copy leaves the source intact', async () => {
    const { store, ledger } = setup();
    const a = ledger.reserve('active', 1);
    if (a === null) throw new Error('reserve');
    const h = ledger.access(a);
    const data = new Uint8Array(600).map((_, i) => i & 0xff);
    for (let at = 0; at < 600; at += 200) await h?.append(data.subarray(at, at + 200));
    const i1 = ledger.reserve('idle', 1);
    if (i1 === null) throw new Error('reserve');
    store.failWritesAfterBytes = store.writtenBytes + 300;
    expect(await ledger.transfer(a, i1, { offset: 0, length: 600 })).toEqual({
      ok: false,
      reason: 'store-failed',
    });
    expect(ledger.chargedBytes()).toBe(4096 + 1024);
    expect(await ledger.digest(a, { offset: 0, length: 600 })).toEqual({
      ok: true,
      value: sha256(data),
    });
    expect(await ledger.release(i1)).toMatchObject({ ok: true });
    expect(store.regionIsZero(i1.region)).toBe(true);

    store.failWritesAfterBytes = -1;
    const i2 = ledger.reserve('idle', 1);
    if (i2 === null) throw new Error('reserve');
    expect(await ledger.transfer(a, i2, { offset: 0, length: 600 })).toEqual({
      ok: true,
      value: sha256(data),
    });
    expect(await ledger.transfer(a, i2, { offset: 0, length: 600 })).toEqual({
      ok: false,
      reason: 'checkpoint-too-large',
    });
    const foreign = ledger.reserve('idle', 2);
    if (foreign === null) throw new Error('reserve');
    expect(await ledger.transfer(a, foreign, { offset: 0, length: 6 })).toEqual({
      ok: false,
      reason: 'stale-lease',
    });
    expect(ledger.counters().bytesCopied).toBe(600 + 256);
  });

  test('a region that cannot be zeroed stays charged and is never reused', async () => {
    const { store, ledger } = setup();
    const ids = [1, 2, 3, 4].map((o) => ledger.reserve('idle', o));
    if (ids.some((x) => x === null)) throw new Error('reserve');
    const [r0, r1, r2, r3] = ids as NonNullable<(typeof ids)[number]>[];
    await ledger.access(r0)?.append(new Uint8Array(8).fill(1));
    store.failZero = true;
    expect(await ledger.release(r0)).toEqual({ ok: false, reason: 'store-failed' });
    store.failZero = false;
    for (const r of [r1, r2, r3]) expect(await ledger.release(r)).toMatchObject({ ok: true });
    expect(ledger.free('idle')).toBe(3);
    expect(ledger.counters()).toMatchObject({ failedRegions: 1, chargedBytes: 1024 });
  });
});

describe('save slot', () => {
  const setup = (maxQueued = 1) => {
    const profile = tinyProfile();
    const store = new MemoryRegionStore(layoutFor(profile));
    const ledger = new StorageLedger(store, profile.ioChunkBytes);
    return { store, ledger, slot: new SaveSlot(ledger, maxQueued) };
  };

  test('refuses an oversized bound before it queues', async () => {
    const { slot } = setup();
    expect(await slot.acquire(1, 4097)).toEqual({ ok: false, reason: 'save-too-large' });
    expect(await slot.acquire(1, 0)).toEqual({ ok: false, reason: 'invalid-argument' });
    expect(slot.queuedCount()).toBe(0);
  });

  test('serializes saves in order and zeroes the slot between them', async () => {
    const { store, ledger, slot } = setup();
    const order: string[] = [];
    const first = await slot.acquire(1, 4096);
    if (!first.ok) throw new Error(first.reason);
    order.push('first-acquired');
    let queued = false;
    const second = slot
      .acquire(2, 100, () => (queued = true))
      .then((r) => {
        order.push('second-acquired');
        return r;
      });
    expect(queued).toBe(true);
    expect(await slot.acquire(3, 100)).toEqual({ ok: false, reason: 'save-queue-full' });
    expect(await slot.acquire(1, 100)).toEqual({ ok: false, reason: 'session-busy' });
    await first.value.access.append(new Uint8Array(256).fill(3));
    order.push('first-released');
    expect(await slot.release(first.value)).toMatchObject({ ok: true });
    expect(await slot.release(first.value)).toEqual({ ok: false, reason: 'stale-lease' });
    const s = await second;
    expect(order).toEqual(['first-acquired', 'first-released', 'second-acquired']);
    if (!s.ok) throw new Error(s.reason);
    expect(store.regionIsZero(0)).toBe(true);
    // The grant is bounded by its declared output size, not by the slot.
    expect(await s.value.access.append(new Uint8Array(100))).toMatchObject({ ok: true });
    expect(await s.value.access.append(new Uint8Array(1))).toEqual({
      ok: false,
      reason: 'region-full',
    });
    expect(ledger.chargedBytes()).toBe(4096);
    await slot.release(s.value);
    expect(ledger.chargedBytes()).toBe(0);
  });
});

describe('ledger rewind', () => {
  const setup = () => {
    const profile = tinyProfile();
    const store = new MemoryRegionStore(layoutFor(profile));
    return { store, ledger: new StorageLedger(store, profile.ioChunkBytes) };
  };
  const bytesAt = (store: MemoryRegionStore, region: number, from: number, to: number) => {
    const r = store.layout.regions[region];
    return store.bytes.subarray(r.start + from, r.start + to);
  };

  test('keeps the bytes before the mark, zeroes the rest and frees the capacity', async () => {
    const { store, ledger } = setup();
    const r = ledger.reserve('idle', 1);
    if (r === null) throw new Error('reserve');
    const h = ledger.access(r);
    await h?.append(new Uint8Array(100).fill(1));
    const mark = ledger.used(r);
    for (let i = 0; i < 3; i++) await h?.append(new Uint8Array(256).fill(9));
    expect(await h?.append(new Uint8Array(200))).toEqual({ ok: false, reason: 'region-full' });
    expect(await ledger.rewind(r, mark + 1000)).toEqual({ ok: false, reason: 'invalid-argument' });
    expect(await ledger.rewind(r, mark)).toEqual({ ok: true, value: undefined });
    expect(h?.revoked).toBe(true);
    expect(ledger.used(r)).toBe(100);
    expect(bytesAt(store, r.region, 0, 100).every((b) => b === 1)).toBe(true);
    expect(bytesAt(store, r.region, 100, 1024).every((b) => b === 0)).toBe(true);
    const again = ledger.access(r);
    for (let i = 0; i < 3; i++)
      expect(await again?.append(new Uint8Array(256).fill(5))).toMatchObject({ ok: true });
    expect(await again?.read(100, 4)).toEqual({ ok: true, value: new Uint8Array(4).fill(5) });
    expect(ledger.counters().rewinds).toBe(1);
  });

  test('a failed append after the mark no longer damages the region once rewound', async () => {
    const { store, ledger } = setup();
    const r = ledger.reserve('idle', 1);
    if (r === null) throw new Error('reserve');
    const h = ledger.access(r);
    await h?.append(new Uint8Array(10).fill(2));
    store.failWritesAfterBytes = store.writtenBytes + 4;
    expect(await h?.append(new Uint8Array(8).fill(3))).toEqual({
      ok: false,
      reason: 'store-failed',
    });
    expect(await h?.append(new Uint8Array(1))).toEqual({ ok: false, reason: 'store-failed' });
    store.failWritesAfterBytes = -1;
    expect(await ledger.rewind(r, 10)).toMatchObject({ ok: true });
    expect(await ledger.access(r)?.append(new Uint8Array(2).fill(4))).toMatchObject({
      ok: true,
      value: { offset: 10 },
    });
  });

  test('zeroing that fails still moves the cursor; release later zeroes the leftover bytes', async () => {
    const { store, ledger } = setup();
    const r = ledger.reserve('idle', 1);
    if (r === null) throw new Error('reserve');
    const h = ledger.access(r);
    await h?.append(new Uint8Array(20).fill(7));
    store.failWritesAfterBytes = store.writtenBytes;
    expect(await ledger.rewind(r, 4)).toMatchObject({ ok: true });
    expect(ledger.used(r)).toBe(4);
    expect(bytesAt(store, r.region, 4, 20).some((b) => b === 7)).toBe(true);
    expect(await ledger.access(r)?.read(4, 1)).toEqual({
      ok: false,
      reason: 'read-outside-region',
    });
    store.failWritesAfterBytes = -1;
    expect(await ledger.release(r)).toMatchObject({ ok: true });
    expect(store.regionIsZero(r.region)).toBe(true);
  });

  test('an append in flight finishes before the rewind; a release during the rewind wins', async () => {
    const { store, ledger } = setup();
    const r = ledger.reserve('idle', 1);
    if (r === null) throw new Error('reserve');
    const h = ledger.access(r);
    await h?.append(new Uint8Array(8).fill(1));
    let open = () => {};
    store.writeDelay = new Promise<void>((resolve) => (open = resolve));
    const write = h?.append(new Uint8Array(8).fill(6));
    const rewound = ledger.rewind(r, 8);
    expect(ledger.access(r)).toBeNull();
    const released = ledger.release(r);
    store.writeDelay = null;
    open();
    expect(await write).toMatchObject({ ok: true });
    expect(await rewound).toMatchObject({ ok: false, reason: 'stale-lease' });
    expect(await released).toMatchObject({ ok: true });
    expect(store.regionIsZero(r.region)).toBe(true);
  });
});
