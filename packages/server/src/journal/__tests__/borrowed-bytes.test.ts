/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The journal keeps no view of bytes that it borrowed: a region read that reuses one buffer, a
// `Buffer` view, or a caller buffer that changes or detaches during a wait. `slice` of a `Buffer`
// is a view, so every kept byte is a copy. Small synthetic bytes in memory.
import { describe, expect, test } from 'bun:test';
import type { LedgerResult, RegionAccess } from '../../residency/storage-ledger.ts';
import { createJournal, openJournal } from '../journal.ts';
import { LeaseRegion, TAIL_BYTES, type WriterLedger } from '../lease-region.ts';
import { ReceiptWindow } from '../receipts.ts';
import { createJournalStorage, openJournalStorage } from '../storage.ts';
import {
  baseOf,
  bytesOf,
  collect,
  command,
  commandsOf,
  digestOf,
  generation,
  journalOf,
  limits,
  MemoryJournalRegion,
  stream,
} from './doubles.ts';
import { init, ledgerFixture, limitsFor, storageOf } from './lease-fixture.ts';

/** Every read returns a `Buffer` view of one shared buffer, which the next read overwrites. */
class ScratchRegion extends MemoryJournalRegion {
  readonly scratch = new Uint8Array(4096);
  override async read(offset: number, length: number) {
    const read = await super.read(offset, length);
    if (read === null) return null;
    this.scratch.set(read);
    return Buffer.from(this.scratch.buffer, 0, length);
  }
}

async function journalIn(region: MemoryJournalRegion, base: Uint8Array) {
  const journal = journalOf(
    await createJournal(region, limits(), {
      generation: generation(),
      writerToken: 1,
      base: { declaredBytes: base.byteLength, bytes: stream(base).iterable },
    })
  );
  expect((await journal.commit(command(1, 2, 'A1=17'))).kind).toBe('durable');
  expect((await journal.commit(command(2, 3, 'A1=29'))).kind).toBe('durable');
  return journalOf(await openJournal(region, limits(), region.synced));
}

describe('replay keeps no view of a region read', () => {
  for (const base of [Uint8Array.of(103, 21, 34, 8), bytesOf(1300, 4)])
    test(`a reused read buffer changes no item, base of ${base.byteLength} bytes`, async () => {
      const region = new ScratchRegion(8192);
      const journal = await journalIn(region, base);
      const items = await collect(journal);
      expect(items.some((i) => i.kind === 'failed')).toBe(false);
      // Reads after the replay reuse the buffer again: the items must not change.
      await region.read(0, 64);
      expect(baseOf(items)).toEqual(base);
      expect(commandsOf(items).map((c) => c.text)).toEqual(['A1=17', 'A1=29']);
      for (const i of items)
        if (i.kind !== 'failed')
          expect(Buffer.isBuffer(i.kind === 'base' ? i.bytes : i.payload)).toBe(false);
    });

  test('the control: a region with fresh reads gives the same items', async () => {
    const base = Uint8Array.of(103, 21, 34, 8);
    const items = await collect(await journalIn(new MemoryJournalRegion(8192), base));
    expect(baseOf(items)).toEqual(base);
    expect(commandsOf(items).map((c) => c.text)).toEqual(['A1=17', 'A1=29']);
  });
});

describe('receipts keep copies of their digests', () => {
  test('a digest given as a Buffer view stays the same after its memory changes', () => {
    const memory = new Uint8Array(64);
    memory.set(digestOf('A1=17'), 16);
    const view = Buffer.from(memory.buffer, 16, 32);
    const w = new ReceiptWindow(4);
    w.record(1, 2, view);
    memory.fill(0);
    expect(w.lookup(1, digestOf('A1=17'))).toEqual({ kind: 'duplicate', revision: 2 });
  });

  test('a snapshot loaded from a Buffer view stays the same after its memory changes', () => {
    const source = new ReceiptWindow(4);
    source.record(3, 4, digestOf('A1=29'));
    const encoded = new Uint8Array(source.encodedBytes());
    source.encode(encoded, 0);
    const memory = new Uint8Array(encoded.byteLength + 8);
    memory.set(encoded, 8);
    const loaded = new ReceiptWindow(4);
    expect(loaded.load(Buffer.from(memory.buffer, 8, encoded.byteLength), 0, 4)).toBe(true);
    memory.fill(0);
    expect(loaded.lookup(3, digestOf('A1=29'))).toEqual({ kind: 'duplicate', revision: 4 });
  });
});

describe('lease region: the digest and the cached bytes describe what was written', () => {
  test('a caller buffer that changes during the append changes neither', async () => {
    const f = ledgerFixture();
    const region = new LeaseRegion(f.ledger, 4096);
    const access = f.lease();
    const claim = region.claimFor(access, null);
    if (typeof claim !== 'number') throw new Error(claim);
    region.use(access, claim);
    const input = Buffer.alloc(200, 7);
    const appended = region.append(input);
    input.fill(1);
    expect((await appended).ok).toBe(true);
    expect(await region.sync()).toBe(true);
    const ledger = await f.ledger.digest(f.res, { offset: 0, length: 200 });
    const digest = region.digest();
    expect(digest).not.toBeNull();
    expect(ledger.ok ? ledger.value : null).toBe(digest as string);
    expect(region.expected().tail).toEqual(new Uint8Array(TAIL_BYTES).fill(7));
    expect(region.expected().head.every((b) => b === 7)).toBe(true);
  });

  test('a rehash over reads that share one buffer caches its own tail', async () => {
    const data = bytesOf(1200, 6);
    const scratch = new Uint8Array(512);
    const ok = <T>(value: T): LedgerResult<T> => ({ ok: true, value });
    const access: RegionAccess = {
      kind: 'active',
      capacity: 4096,
      size: data.byteLength,
      revoked: false,
      append: async () => ({ ok: false, reason: 'handle-revoked' }),
      sync: async () => ok(undefined),
      read: async (offset, length) => {
        scratch.set(data.subarray(offset, offset + length));
        return ok(Buffer.from(scratch.buffer, 0, length));
      },
    };
    const ledger: WriterLedger = {
      claimWriter: () => ok(1),
      rewindWriter: async () => ok(undefined),
    };
    const region = new LeaseRegion(ledger, 4096);
    region.use(access, 1);
    expect(await region.rehash(512)).toBe(true);
    await access.read(0, 512);
    expect(region.expected().tail).toEqual(data.subarray(data.byteLength - TAIL_BYTES));
  });
});

describe('replay metadata counts the bytes that the journal wrote', () => {
  test('a payload detached during the commit keeps the counted payload bytes', async () => {
    const f = ledgerFixture();
    const held = f.lease();
    const L = limitsFor();
    const storage = storageOf(await createJournalStorage(f.ledger, held, L, init()));
    const c = command(1, 2, 'A1=17');
    const pending = storage.journal.commit(c);
    structuredClone(c.payload, { transfer: [c.payload.buffer] });
    expect(c.payload.byteLength).toBe(0);
    expect(await pending).toEqual({ kind: 'durable', revision: 2, sequence: 4 });
    const before = storage.replayInfo();
    expect(before.replay.payloadBytes).toBe(5);
    f.ledger.revoke(held);
    const reopened = storageOf(
      await openJournalStorage(f.ledger, f.lease(), L, before.durableBytes)
    );
    expect(reopened.replayInfo().replay).toEqual(before.replay);
    expect(commandsOf(await collect(reopened.journal))).toEqual([
      { requestId: 1, revision: 2, text: 'A1=17' },
    ]);
  });
});
