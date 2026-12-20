/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Compaction transfer into an empty region, and the adapter over residency storage. Synthetic
// bytes in memory only; the residency case uses the in-memory region store of the residency tests.
import { describe, expect, test } from 'bun:test';
import { layoutFor } from '../../residency/region-store.ts';
import { type RegionAccess, StorageLedger } from '../../residency/storage-ledger.ts';
import { MemoryRegionStore, tinyProfile } from '../../residency/__tests__/doubles.ts';
import { compactJournal } from '../compact.ts';
import { createJournal, openJournal } from '../journal.ts';
import { journalLimits } from '../limits.ts';
import { residencyRegion } from '../region.ts';
import {
  baseOf,
  bytesOf,
  collect,
  command,
  commandsOf,
  digestOf,
  expectNoFailure,
  generation,
  journalOf,
  limits,
  MemoryJournalRegion,
  stream,
  toyImage,
  toyVerifier,
} from './doubles.ts';

const L = limits();

/** A journal whose base was promoted past six commands, with one command after it. */
async function promoted() {
  const region = new MemoryJournalRegion(16384);
  const base = bytesOf(1500, 2);
  const journal = journalOf(
    await createJournal(region, L, {
      generation: generation(),
      writerToken: 1,
      base: { declaredBytes: base.byteLength, bytes: stream(base).iterable },
    })
  );
  for (let id = 1; id <= 6; id++) await journal.commit(command(id, id + 1));
  await journal.fence(2);
  const image = await toyImage(journal, 800);
  await journal.checkpoint({ revision: 7, declaredBytes: 800, bytes: stream(image).iterable });
  await journal.commit(command(7, 8, 'op-7', 2));
  expect((await journal.promote(journal.state.sequence, toyVerifier())).kind).toBe('durable');
  await journal.commit(command(8, 9, 'op-8', 2));
  return { region, journal, image };
}

describe('compaction', () => {
  test('copies the base and later frames into an empty region and verifies them', async () => {
    const { region, journal, image } = await promoted();
    const target = new MemoryJournalRegion(8192);
    const before = journal.state;
    const r = await compactJournal(journal, target, toyVerifier());
    const copy = journalOf(r);
    expect(target.size).toBeLessThan(region.size);
    expect(target.largestIo).toBeLessThanOrEqual(L.chunkBytes);
    expect(copy.state).toEqual({ ...before, bytes: target.size, capacity: 8192 });
    expect(copy.generation()).toEqual(journal.generation());
    const items = await collect(copy);
    expectNoFailure(items);
    expect(baseOf(items)).toEqual(image);
    expect(commandsOf(items).map((c) => c.requestId)).toEqual([7, 8]);
    // The source is retired; the copy is the journal now.
    expect(journal.state.closed).toBe(true);
    expect(await journal.commit(command(9, 10, 'op-9', 2))).toEqual({
      kind: 'refused',
      reason: 'closed',
    });
    // Stale commands after compaction: receipts from before the base survive, the fence survives.
    expect(await copy.commit(command(6, 7, 'op-6', 2))).toEqual({ kind: 'duplicate', revision: 7 });
    expect(await copy.commit(command(2, 3, 'op-2', 2))).toEqual({
      kind: 'refused',
      reason: 'expired',
    });
    expect(await copy.commit(command(9, 10, 'op-9', 1))).toEqual({
      kind: 'refused',
      reason: 'stale-writer',
    });
    expect((await copy.commit(command(9, 10, 'op-9', 2))).kind).toBe('durable');
    const reopened = journalOf(await openJournal(target, L));
    expect(reopened.state).toEqual(copy.state);
    expect(reopened.lookup(9, digestOf('op-9'))).toEqual({ kind: 'duplicate', revision: 10 });
  });

  test('keeps a pending checkpoint and the commands that older undo needs', async () => {
    const region = new MemoryJournalRegion(16384);
    const base = bytesOf(900, 6);
    const journal = journalOf(
      await createJournal(region, L, {
        generation: generation(),
        writerToken: 1,
        base: { declaredBytes: 900, bytes: stream(base).iterable },
      })
    );
    await journal.commit(command(1, 2));
    await journal.checkpoint({
      revision: 2,
      declaredBytes: 300,
      bytes: stream(bytesOf(300)).iterable,
    });
    await journal.commit(command(2, 3));
    const copy = journalOf(
      await compactJournal(journal, new MemoryJournalRegion(8192), toyVerifier())
    );
    expect(copy.state.pending).toEqual(journal.state.pending);
    const items = await collect(copy);
    expect(baseOf(items)).toEqual(base);
    expect(commandsOf(items).map((c) => c.requestId)).toEqual([1, 2]);
  });

  test('refuses a target that is not empty or too small before any byte', async () => {
    const { journal } = await promoted();
    const used = new MemoryJournalRegion(8192);
    await used.append(new Uint8Array(4));
    expect(await compactJournal(journal, used, toyVerifier())).toEqual({
      ok: false,
      reason: 'not-empty',
    });
    const small = new MemoryJournalRegion(1024);
    expect(await compactJournal(journal, small, toyVerifier())).toEqual({
      ok: false,
      reason: 'capacity',
    });
    expect(small.size).toBe(0);
    expect(journal.state.closed).toBe(false);
  });

  test('a failed copy leaves the source open and unchanged and the target empty', async () => {
    const { region, journal } = await promoted();
    const bytes = region.bytes.slice(0, region.size);
    for (const fault of ['append', 'sync', 'read'] as const) {
      const target = new MemoryJournalRegion(8192);
      if (fault === 'append') target.failAppendIn = 2;
      if (fault === 'sync') target.failSyncIn = 0;
      if (fault === 'read') region.failReads = true;
      const r = await compactJournal(journal, target, toyVerifier());
      region.failReads = false;
      expect(r).toEqual({ ok: false, reason: fault === 'read' ? 'read' : 'store' });
      expect(target.size).toBe(0);
      expect(journal.state.closed).toBe(false);
      expect(region.bytes.slice(0, region.size)).toEqual(bytes);
    }
    expect((await journal.commit(command(9, 10, 'op-9', 2))).kind).toBe('durable');
  });

  test('refuses while another operation runs, and refuses a closed source', async () => {
    const { region, journal } = await promoted();
    const running = journal.commit(command(9, 10, 'op-9', 2));
    expect(await compactJournal(journal, new MemoryJournalRegion(8192), toyVerifier())).toEqual({
      ok: false,
      reason: 'busy',
    });
    await running;
    region.failSyncIn = 0;
    await journal.commit(command(10, 11, 'op-10', 2));
    expect(await compactJournal(journal, new MemoryJournalRegion(8192), toyVerifier())).toEqual({
      ok: false,
      reason: 'closed',
    });
  });
});

describe('residency adapter', () => {
  test('takes a new handle when the owner revokes the one it holds', async () => {
    const profile = tinyProfile({
      activeStorageBytes: 8192,
      ioChunkBytes: 512,
      totalStorageBytes: 32768,
    });
    const ledger = new StorageLedger(
      new MemoryRegionStore(layoutFor(profile)),
      profile.ioChunkBytes
    );
    const res = ledger.reserve('active', 1);
    if (res === null) throw new Error('no region');
    const handles: RegionAccess[] = [];
    const region = residencyRegion({
      access: () => {
        const h = ledger.access(res);
        if (h !== null) handles.push(h);
        return h;
      },
      revoke: (h) => ledger.revoke(h),
      rewind: (n) => ledger.rewind(res, n),
    });
    const l = journalLimits(profile.ioChunkBytes, { receiptLimit: 4 });
    if (l === null) throw new Error('limits');
    const journal = journalOf(
      await createJournal(region, l, {
        generation: generation(),
        writerToken: 1,
        base: { declaredBytes: 600, bytes: stream(bytesOf(600)).iterable },
      })
    );
    ledger.revoke(handles[handles.length - 1]);
    expect((await journal.commit(command(1, 2))).kind).toBe('durable');
    expect(handles.length).toBe(2);
    // A released region gives no handle: the journal closes and writes nothing.
    expect((await ledger.release(res)).ok).toBe(true);
    expect(await journal.commit(command(2, 3))).toEqual({ kind: 'refused', reason: 'closed' });
  });

  test('a journal over residency regions survives a rewind and compacts into another region', async () => {
    const profile = tinyProfile({
      activeStorageBytes: 8192,
      ioChunkBytes: 512,
      totalStorageBytes: 32768,
    });
    const store = new MemoryRegionStore(layoutFor(profile));
    const ledger = new StorageLedger(store, profile.ioChunkBytes);
    const portFor = (owner: number) => {
      const res = ledger.reserve('active', owner);
      if (res === null) throw new Error('no region');
      return {
        res,
        port: {
          access: () => ledger.access(res),
          revoke: (a: Parameters<StorageLedger['revoke']>[0]) => ledger.revoke(a),
          rewind: (n: number) => ledger.rewind(res, n),
        },
      };
    };
    const a = portFor(1);
    const region = residencyRegion(a.port);
    const l = journalLimits(profile.ioChunkBytes, { receiptLimit: 4 });
    if (l === null) throw new Error('limits');
    const base = bytesOf(2000, 8);
    const journal = journalOf(
      await createJournal(region, l, {
        generation: generation(),
        writerToken: 1,
        base: { declaredBytes: 2000, bytes: stream(base, [700]).iterable },
      })
    );
    expect((await journal.commit(command(1, 2))).kind).toBe('durable');
    // A store write failure: the ledger rewinds, revokes the handle, and the adapter takes a new one.
    store.failWritesAfterBytes = store.writtenBytes + 10;
    expect(await journal.commit(command(2, 3))).toEqual({ kind: 'unknown' });
    store.failWritesAfterBytes = -1;
    const reopened = journalOf(await openJournal(region, l));
    expect(reopened.state.revision).toBe(2);
    expect((await reopened.commit(command(2, 3))).kind).toBe('durable');
    const b = portFor(2);
    const copy = journalOf(await compactJournal(reopened, residencyRegion(b.port), toyVerifier()));
    const items = await collect(copy);
    expectNoFailure(items);
    expect(baseOf(items)).toEqual(base);
    expect(commandsOf(items).map((c) => c.requestId)).toEqual([1, 2]);
    // The owner releases the old region after the verified copy.
    expect((await ledger.release(a.res)).ok).toBe(true);
    expect(store.regionIsZero(a.res.region)).toBe(true);
    expect((await copy.commit(command(3, 4))).kind).toBe('durable');
  });
});
