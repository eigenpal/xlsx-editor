/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Reopen and replay: frame checks, torn tails, corruption, checkpoints, and promotion that keeps
// older undo and redo entries replayable. Synthetic bytes in memory only.
import { describe, expect, test } from 'bun:test';
import { HEADER_BYTES } from '../frame.ts';
import { createJournal, openJournal } from '../journal.ts';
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
const BASE = bytesOf(1200, 3);

async function withCommands(n: number, capacity = 16384) {
  const region = new MemoryJournalRegion(capacity);
  const journal = journalOf(
    await createJournal(region, L, {
      generation: generation(),
      writerToken: 1,
      base: { declaredBytes: BASE.byteLength, bytes: stream(BASE).iterable },
    })
  );
  const ends: number[] = [];
  for (let id = 1; id <= n; id++) {
    expect((await journal.commit(command(id, id + 1))).kind).toBe('durable');
    ends.push(region.size);
  }
  return { region, journal, ends };
}

describe('torn tail', () => {
  test('a partial last frame is rewound; the durable frames stay', async () => {
    const { region, ends } = await withCommands(3);
    for (const cut of [
      ends[1] + 1,
      ends[1] + HEADER_BYTES - 1,
      ends[1] + HEADER_BYTES + 3,
      ends[2] - 1,
    ]) {
      const crashed = region.crashAt(cut);
      const j = journalOf(await openJournal(crashed, L));
      expect(j.state.revision).toBe(3);
      expect(crashed.size).toBe(ends[1]);
      expect(j.counters().tornBytes).toBe(cut - ends[1]);
      expect(commandsOf(await collect(j)).map((c) => c.requestId)).toEqual([1, 2]);
      // The journal accepts the lost command again.
      expect((await j.commit(command(3, 4))).kind).toBe('durable');
    }
  });

  test('a CRC flip in the last frame is a torn tail', async () => {
    const { region, ends } = await withCommands(3);
    const crashed = region.crashKeepAll();
    crashed.bytes[ends[2] - 2] ^= 0x01;
    const j = journalOf(await openJournal(crashed, L));
    expect(j.state.revision).toBe(3);
    expect(crashed.size).toBe(ends[1]);
  });

  test('a torn checkpoint is dropped and the old base stays', async () => {
    const { region, journal } = await withCommands(2);
    const before = region.size;
    expect(
      (
        await journal.checkpoint({
          revision: 3,
          declaredBytes: 900,
          bytes: stream(bytesOf(900, 5)).iterable,
        })
      ).kind
    ).toBe('durable');
    for (const cut of [before + 10, before + 500, region.size - 1]) {
      const crashed = region.crashAt(cut);
      const j = journalOf(await openJournal(crashed, L));
      expect(j.state.pending).toBeNull();
      expect(crashed.size).toBe(before);
      const items = await collect(j);
      expectNoFailure(items);
      expect(baseOf(items)).toEqual(BASE);
    }
  });

  test('a torn create has no base', async () => {
    const region = new MemoryJournalRegion(8192);
    await createJournal(region, L, {
      generation: generation(),
      writerToken: 1,
      base: { declaredBytes: BASE.byteLength, bytes: stream(BASE).iterable },
    });
    expect(await openJournal(region.crashAt(300), L)).toEqual({ ok: false, reason: 'no-base' });
    expect(await openJournal(region.crashAt(20), L)).toEqual({ ok: false, reason: 'no-base' });
  });
});

describe('corruption', () => {
  test('a flipped bit before durable frames is refused, never truncated', async () => {
    const { region, ends } = await withCommands(4);
    // Payload byte of command 2, then header byte of command 2.
    for (const at of [ends[1] - 3, ends[0] + 9]) {
      const crashed = region.crashKeepAll();
      crashed.bytes[at] ^= 0x10;
      const size = crashed.size;
      expect(await openJournal(crashed, L)).toEqual({ ok: false, reason: 'corrupt' });
      expect(crashed.size).toBe(size);
    }
  });

  test('a changed base body byte fails the digest at open and at replay', async () => {
    const { region, journal } = await withCommands(1);
    const crashed = region.crashKeepAll();
    crashed.bytes[HEADER_BYTES + 24 + HEADER_BYTES + 8 + 600] ^= 0xff;
    expect(await openJournal(crashed, L)).toEqual({ ok: false, reason: 'digest' });
    region.bytes[HEADER_BYTES + 24 + HEADER_BYTES + 8 + 600] ^= 0xff;
    const items = await collect(journal);
    expect(items.at(-1)).toEqual({ kind: 'failed', reason: 'digest' });
    // No base piece is given before the digest check fails on the last piece.
    expect(baseOf(items).byteLength).toBeLessThan(BASE.byteLength);
  });

  test('a read failure refuses the open', async () => {
    const { region } = await withCommands(1);
    region.failReads = true;
    expect(await openJournal(region, L)).toEqual({ ok: false, reason: 'read' });
  });

  test('a journal written with larger limits is refused, never truncated, with smaller ones', async () => {
    const { region, journal } = await withCommands(1);
    await journal.commit(command(2, 3, 'q'.repeat(100)));
    const size = region.size;
    const small = limits(512, { maxPayloadBytes: 8, receiptLimit: 1 });
    expect(await openJournal(region, small)).toEqual({ ok: false, reason: 'corrupt' });
    expect(region.size).toBe(size);
    // A torn frame with such a header is refused too: its length does not fit these limits.
    const torn = region.crashAt(size - 40);
    expect(await openJournal(torn, small)).toEqual({ ok: false, reason: 'corrupt' });
    expect(torn.size).toBe(size - 40);
  });
});

describe('checkpoint and promotion', () => {
  test('a pending checkpoint keeps the old base until no retained entry predates it', async () => {
    const { region, journal } = await withCommands(3);
    const image = await toyImage(journal, 1000);
    const source = stream(image, [600, 600]);
    expect(
      (await journal.checkpoint({ revision: 4, declaredBytes: 1000, bytes: source.iterable })).kind
    ).toBe('durable');
    const pending = journal.state.pending;
    expect(pending).toMatchObject({ revision: 4, bodyBytes: 1000 });
    if (pending === null) throw new Error('pending');
    const verify = toyVerifier();
    // Undo of command 1 is still retained: its frame is before the checkpoint.
    expect(await journal.promote(3, verify)).toEqual({ kind: 'refused', reason: 'retained' });
    expect(await journal.promote(pending.endSequence, verify)).toEqual({
      kind: 'refused',
      reason: 'retained',
    });
    expect((await journal.commit(command(4, 5))).kind).toBe('durable');
    const items = await collect(journal);
    expect(baseOf(items)).toEqual(BASE);
    expect(commandsOf(items).map((c) => c.requestId)).toEqual([1, 2, 3, 4]);
    // The oldest retained entry now comes from command 4, after the checkpoint.
    const retained = journal.state.sequence;
    expect(await journal.promote(retained + 1, verify)).toEqual({
      kind: 'refused',
      reason: 'invalid',
    });
    expect(verify.seen).toEqual([]);
    expect((await journal.promote(retained, verify)).kind).toBe('durable');
    expect(verify.seen.map((c) => [c.purpose, c.revision, c.source.base.revision])).toEqual([
      ['promote', 5, 1],
    ]);
    expect(verify.seen[0]?.candidate).toMatchObject({
      origin: 'promoted',
      base: { revision: 4, bodyBytes: 1000 },
      commands: 1,
    });
    expect(journal.state.base).toMatchObject({ revision: 4, bodyBytes: 1000 });
    expect(journal.state.pending).toBeNull();
    const after = await collect(journal);
    expectNoFailure(after);
    expect(baseOf(after)).toEqual(image);
    expect(commandsOf(after).map((c) => c.requestId)).toEqual([4]);
    const reopened = journalOf(await openJournal(region, L));
    expect(reopened.state).toEqual(journal.state);
    expect(baseOf(await collect(reopened))).toEqual(image);
    // Receipts from before the new base stay in the window.
    expect(reopened.lookup(2, digestOf('op-2'))).toEqual({ kind: 'duplicate', revision: 3 });
    expect(await journal.promote(null, verify)).toEqual({ kind: 'refused', reason: 'no-pending' });
  });

  test('a checkpoint of another revision or a bad source is refused and keeps the journal open', async () => {
    const { region, journal } = await withCommands(1);
    const size = region.size;
    expect(
      await journal.checkpoint({
        revision: 1,
        declaredBytes: 10,
        bytes: stream(bytesOf(10)).iterable,
      })
    ).toEqual({
      kind: 'refused',
      reason: 'revision',
    });
    expect(
      await journal.checkpoint({
        revision: 2,
        declaredBytes: 10,
        bytes: stream(bytesOf(9)).iterable,
      })
    ).toEqual({
      kind: 'refused',
      reason: 'source',
    });
    const throwing: AsyncIterable<Uint8Array> = {
      async *[Symbol.asyncIterator]() {
        yield bytesOf(5);
        throw new Error('upload ended');
      },
    };
    expect(await journal.checkpoint({ revision: 2, declaredBytes: 10, bytes: throwing })).toEqual({
      kind: 'refused',
      reason: 'source',
    });
    expect(region.size).toBe(size);
    expect(journal.state.closed).toBe(false);
    expect((await journal.commit(command(2, 3))).kind).toBe('durable');
  });

  test('a sync failure after a checkpoint is unknown; reopen finds the old base', async () => {
    const { region, journal } = await withCommands(1);
    region.failSyncIn = 0;
    expect(
      await journal.checkpoint({
        revision: 2,
        declaredBytes: 700,
        bytes: stream(bytesOf(700)).iterable,
      })
    ).toEqual({
      kind: 'unknown',
    });
    expect(journal.state.closed).toBe(true);
    const reopened = journalOf(await openJournal(region, L));
    expect(reopened.state.pending).toBeNull();
    expect(reopened.state.revision).toBe(2);
  });

  test('the receipt window is the same after a checkpoint snapshot and reopen', async () => {
    const { region, journal } = await withCommands(6);
    await journal.checkpoint({
      revision: 7,
      declaredBytes: 100,
      bytes: stream(bytesOf(100)).iterable,
    });
    await journal.commit(command(7, 8));
    const reopened = journalOf(await openJournal(region, L));
    for (let id = 1; id <= 7; id++) {
      expect(reopened.lookup(id, digestOf(`op-${id}`))).toEqual(
        journal.lookup(id, digestOf(`op-${id}`))
      );
    }
    expect(reopened.state.receipts).toBe(4);
  });
});
