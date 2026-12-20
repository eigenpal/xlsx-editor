/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The journal write path: create with a streamed base, commits and receipts, the durable fence,
// capacity before the first byte, and the `unknown` outcome. Synthetic bytes in memory only.
import { describe, expect, test } from 'bun:test';
import { createJournal, openJournal } from '../journal.ts';
import { journalLimits } from '../limits.ts';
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

async function created(capacity = 8192, base = bytesOf(1500)) {
  const region = new MemoryJournalRegion(capacity);
  const src = stream(base, [97, 1300, 103]);
  const journal = journalOf(
    await createJournal(region, L, {
      generation: generation(),
      writerToken: 1,
      base: { declaredBytes: base.byteLength, bytes: src.iterable },
    })
  );
  return { region, journal, base, src };
}

describe('journal limits', () => {
  test('derive from the chunk and refuse values that do not fit', () => {
    const l = journalLimits(1024 * 1024);
    expect(l?.receiptLimit).toBe(1024);
    expect(l?.maxPayloadBytes).toBe(1024 * 1024 - 88);
    expect(journalLimits(128)).toBeNull();
    expect(journalLimits(512, { maxPayloadBytes: 512 })).toBeNull();
    expect(journalLimits(512, { receiptLimit: 9 })).toBeNull();
    expect(journalLimits(512, { reserveBytes: 1 })).toBeNull();
    expect(journalLimits(512, { chunkBytes: 256 })).toBeNull();
    expect(journalLimits(0)).toBeNull();
  });
});

describe('create', () => {
  test('streams the base in bounded appends and starts at revision 1', async () => {
    const { region, journal, base, src } = await created();
    expect(src.state.pieces).toBe(3);
    expect(region.largestIo).toBeLessThanOrEqual(L.chunkBytes);
    expect(journal.state).toMatchObject({
      revision: 1,
      writerToken: 1,
      pending: null,
      receipts: 0,
      closed: false,
      base: { revision: 1, bodyBytes: base.byteLength },
    });
    expect(journal.generation()).toEqual(generation());
    expect(region.syncs).toBe(1);
    const items = await collect(journal);
    expectNoFailure(items);
    expect(baseOf(items)).toEqual(base);
    expect(items.every((i) => i.kind !== 'base' || i.bytes.byteLength <= L.chunkBytes)).toBe(true);
    const reopened = journalOf(await openJournal(region, L));
    expect(reopened.state).toEqual(journal.state);
    expect(reopened.generation()).toEqual(generation());
  });

  test('refuses a base whose length differs from the declared length, and leaves the region empty', async () => {
    for (const declared of [1499, 1501]) {
      const region = new MemoryJournalRegion(8192);
      const r = await createJournal(region, L, {
        generation: generation(),
        writerToken: 1,
        base: { declaredBytes: declared, bytes: stream(bytesOf(1500)).iterable },
      });
      expect(r).toEqual({ ok: false, reason: 'source' });
      expect(region.size).toBe(0);
      expect(region.bytes.every((b) => b === 0)).toBe(true);
    }
  });

  test('refuses a base that does not fit before it writes a byte', async () => {
    const region = new MemoryJournalRegion(2048);
    const src = stream(bytesOf(4000));
    const r = await createJournal(region, L, {
      generation: generation(),
      writerToken: 1,
      base: { declaredBytes: 4000, bytes: src.iterable },
    });
    expect(r).toEqual({ ok: false, reason: 'capacity' });
    expect(region.size).toBe(0);
    expect(src.state.pieces).toBe(0);
  });

  test('refuses a region that is not empty, bad input and bad limits', async () => {
    const { region } = await created();
    const base = { declaredBytes: 0, bytes: stream(new Uint8Array(0)).iterable };
    expect(
      await createJournal(region, L, { generation: generation(), writerToken: 1, base })
    ).toEqual({
      ok: false,
      reason: 'not-empty',
    });
    const empty = new MemoryJournalRegion(4096);
    const g = generation();
    expect(
      (await createJournal(empty, L, { generation: g.subarray(1), writerToken: 1, base })).ok
    ).toBe(false);
    expect((await createJournal(empty, L, { generation: g, writerToken: 0, base })).ok).toBe(false);
    expect(
      await createJournal(
        empty,
        { ...L, receiptLimit: 2000 },
        { generation: g, writerToken: 1, base }
      )
    ).toEqual({
      ok: false,
      reason: 'limits',
    });
    expect(await openJournal(empty, L)).toEqual({ ok: false, reason: 'empty' });
  });
});

describe('commit and receipts', () => {
  test('a durable commit is synced with its receipt and replays in order', async () => {
    const { region, journal } = await created();
    const syncs = region.syncs;
    expect(await journal.commit(command(1, 2))).toMatchObject({ kind: 'durable', revision: 2 });
    expect(region.syncs).toBe(syncs + 1);
    // A no-op keeps the revision and still has a receipt.
    expect(await journal.commit(command(2, 2, 'noop'))).toMatchObject({
      kind: 'durable',
      revision: 2,
    });
    expect(await journal.commit(command(3, 3))).toMatchObject({ kind: 'durable', revision: 3 });
    const items = await collect(journal);
    expectNoFailure(items);
    expect(commandsOf(items)).toEqual([
      { requestId: 1, revision: 2, text: 'op-1' },
      { requestId: 2, revision: 2, text: 'noop' },
      { requestId: 3, revision: 3, text: 'op-3' },
    ]);
    const reopened = journalOf(await openJournal(region, L));
    expect(reopened.state.revision).toBe(3);
    expect(reopened.lookup(2, digestOf('noop'))).toEqual({ kind: 'duplicate', revision: 2 });
  });

  test('the payload is copied before the first await', async () => {
    const { journal } = await created();
    const c = command(1, 2, 'abcd');
    const pending = journal.commit(c);
    c.payload.fill(0x7a);
    await pending;
    expect(commandsOf(await collect(journal))[0].text).toBe('abcd');
  });

  test('a duplicate, a conflict and an expired id write no byte', async () => {
    const { region, journal } = await created();
    for (let id = 1; id <= 6; id++) await journal.commit(command(id, id + 1));
    const size = region.size;
    expect(await journal.commit(command(6, 9))).toEqual({ kind: 'duplicate', revision: 7 });
    expect(await journal.commit(command(5, 7, 'other'))).toEqual({
      kind: 'refused',
      reason: 'conflict',
    });
    // The window keeps 4 receipts: ids 1 and 2 are below the watermark.
    expect(journal.lookup(2, digestOf('op-2'))).toEqual({ kind: 'expired' });
    expect(await journal.commit(command(1, 7))).toEqual({ kind: 'refused', reason: 'expired' });
    expect(journal.lookup(3, digestOf('op-3'))).toEqual({ kind: 'duplicate', revision: 4 });
    expect(journal.lookup(99, digestOf('x'))).toEqual({ kind: 'new' });
    expect(region.size).toBe(size);
    expect(journal.state.receipts).toBe(4);
    expect(journal.counters()).toMatchObject({ commits: 6, duplicates: 1, refusals: 2 });
  });

  test('a revision that skips or goes back is refused without a byte', async () => {
    const { region, journal } = await created();
    const size = region.size;
    expect(await journal.commit(command(1, 3))).toEqual({ kind: 'refused', reason: 'revision' });
    expect(await journal.commit(command(1, 0))).toEqual({ kind: 'refused', reason: 'revision' });
    expect(await journal.commit({ ...command(1, 2), contentDigest: new Uint8Array(31) })).toEqual({
      kind: 'refused',
      reason: 'invalid',
    });
    expect(await journal.commit({ ...command(1, 2), requestId: 0 })).toEqual({
      kind: 'refused',
      reason: 'invalid',
    });
    expect(region.size).toBe(size);
  });

  test('a second operation while one runs is refused as busy', async () => {
    const { region, journal } = await created();
    const first = journal.commit(command(1, 2));
    expect(await journal.commit(command(2, 2))).toEqual({ kind: 'refused', reason: 'busy' });
    expect(await journal.fence(2)).toEqual({ kind: 'refused', reason: 'busy' });
    expect((await first).kind).toBe('durable');
    expect(commandsOf(await collect(journal)).map((c) => c.requestId)).toEqual([1]);
    expect(journalOf(await openJournal(region, L)).state.sequence).toBe(journal.state.sequence);
  });
});

// The durable append and its in-memory sequence, revision and receipt must form one operation.
// Step across every await surrounding the write, the sync and the completion of the promise.
for (const initial of ['command', 'fence', 'promotion', 'checkpoint'] as const) {
  test(`an overlapping command never reuses the sequence of a ${initial}`, async () => {
    const failures: number[] = [];
    for (let gap = 0; gap <= 25; gap++) {
      const { region, journal } = await created(8192, Uint8Array.of(7));
      // A checkpoint that holds the state at revision 1, so the toy replay verifies it.
      const body = await toyImage(journal);
      const image = () => ({
        revision: 1,
        declaredBytes: body.length,
        bytes: stream(body).iterable,
      });
      if (initial === 'promotion') expect((await journal.checkpoint(image())).kind).toBe('durable');
      const first =
        initial === 'command'
          ? journal.commit(command(1, 2))
          : initial === 'fence'
            ? journal.fence(2)
            : initial === 'promotion'
              ? journal.promote(null, toyVerifier())
              : journal.checkpoint(image());
      for (let i = 0; i < gap; i++) await Promise.resolve();
      const second = journal.commit(command(initial === 'command' ? 2 : 1, 2));
      const [a, b] = await Promise.all([first, second]);
      expect(a.kind).toBe('durable');
      if (b.kind === 'refused') {
        expect(b.reason === 'busy' || (initial === 'fence' && b.reason === 'stale-writer')).toBe(
          true
        );
      }
      const opened = await openJournal(region, L, region.size);
      if (
        !opened.ok ||
        (b.kind === 'durable' &&
          (initial === 'fence' || (a.kind === 'durable' && a.sequence >= b.sequence)))
      )
        failures.push(gap);
      else {
        expect(opened.journal.state.sequence).toBe(journal.state.sequence);
        expect(opened.journal.state.revision).toBe(journal.state.revision);
      }
    }
    expect(failures).toEqual([]);
  });
}

describe('durable fence', () => {
  test('a fence refuses the old writer before any byte, and survives reopen', async () => {
    const { region, journal } = await created();
    expect(await journal.commit(command(1, 2, 'x', 2))).toEqual({
      kind: 'refused',
      reason: 'unfenced',
    });
    expect((await journal.fence(2)).kind).toBe('durable');
    expect(await journal.fence(2)).toEqual({ kind: 'refused', reason: 'stale-writer' });
    const size = region.size;
    expect(await journal.commit(command(1, 2, 'x', 1))).toEqual({
      kind: 'refused',
      reason: 'stale-writer',
    });
    expect(region.size).toBe(size);
    expect((await journal.commit(command(1, 2, 'x', 2))).kind).toBe('durable');
    const reopened = journalOf(await openJournal(region, L));
    expect(reopened.state.writerToken).toBe(2);
    expect(await reopened.commit(command(2, 3, 'y', 1))).toEqual({
      kind: 'refused',
      reason: 'stale-writer',
    });
  });
});

describe('capacity before the first byte', () => {
  test('a command that would use the reserve is refused; the fence can still use it', async () => {
    const { region, journal } = await created(2400);
    let id = 0;
    while (journal.admit(200) === 'ok') {
      id++;
      expect(
        (await journal.commit(command(id, journal.state.revision + 1, 'p'.repeat(200)))).kind
      ).toBe('durable');
    }
    const size = region.size;
    expect(journal.admit(200)).toBe('capacity');
    expect(
      await journal.commit(command(id + 1, journal.state.revision + 1, 'p'.repeat(200)))
    ).toEqual({
      kind: 'refused',
      reason: 'capacity',
    });
    expect(region.size).toBe(size);
    expect(id).toBe(1);
    expect(journal.admit(L.maxPayloadBytes + 1)).toBe('too-large');
    expect((await journal.fence(2)).kind).toBe('durable');
  });

  test('a checkpoint that does not fit is refused before it reads the source', async () => {
    const { region, journal } = await created(4096);
    const src = stream(bytesOf(3000));
    const size = region.size;
    expect(
      await journal.checkpoint({ revision: 1, declaredBytes: 3000, bytes: src.iterable })
    ).toEqual({
      kind: 'refused',
      reason: 'capacity',
    });
    expect(src.state.pieces).toBe(0);
    expect(region.size).toBe(size);
  });
});

describe('unknown outcome', () => {
  test('a sync failure closes the journal; a retry after reopen applies once', async () => {
    const { region, journal } = await created();
    await journal.commit(command(1, 2));
    const size = region.size;
    region.failSyncIn = 0;
    expect(await journal.commit(command(2, 3))).toEqual({ kind: 'unknown' });
    expect(region.size).toBe(size);
    expect(journal.state.closed).toBe(true);
    expect(journal.lookup(2, digestOf('op-2'))).toEqual({ kind: 'closed' });
    expect(await journal.commit(command(3, 3))).toEqual({ kind: 'refused', reason: 'closed' });
    expect(await collect(journal)).toEqual([{ kind: 'failed', reason: 'closed' }]);
    const reopened = journalOf(await openJournal(region, L));
    expect(reopened.lookup(2, digestOf('op-2'))).toEqual({ kind: 'new' });
    expect(await reopened.commit(command(2, 3))).toMatchObject({ kind: 'durable', revision: 3 });
    expect(commandsOf(await collect(reopened)).map((c) => c.requestId)).toEqual([1, 2]);
  });

  test('a frame that survives the failure gives a duplicate on retry', async () => {
    const { region, journal } = await created();
    region.failSyncIn = 0;
    region.failRewind = true;
    expect(await journal.commit(command(1, 2))).toEqual({ kind: 'unknown' });
    const after = region.crashKeepAll();
    const reopened = journalOf(await openJournal(after, L));
    expect(await reopened.commit(command(1, 2))).toEqual({ kind: 'duplicate', revision: 2 });
    expect(commandsOf(await collect(reopened)).map((c) => c.requestId)).toEqual([1]);
  });

  test('a torn append is rewound and the journal reopens at the last durable frame', async () => {
    const { region, journal } = await created();
    await journal.commit(command(1, 2));
    const size = region.size;
    region.failAppendIn = 0;
    expect(await journal.commit(command(2, 3, 'z'.repeat(300)))).toEqual({ kind: 'unknown' });
    expect(region.size).toBe(size);
    const reopened = journalOf(await openJournal(region, L));
    expect(reopened.state.revision).toBe(2);
    expect(journal.counters().unknown).toBe(1);
  });
});
