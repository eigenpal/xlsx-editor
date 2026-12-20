/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Journal promotion and compaction with real undo history (server task 2.3). An undo after a
// checkpoint can use an entry from before it, and a later edit clears the redo entry that it made,
// so the oldest retained entry is newer than the checkpoint and the checkpoint still cannot replay
// that undo. The production writer handlers replay each candidate in a new in-process worker; a
// frame scan is the fault control. Small synthetic workbooks; no transport and no worker process.
import { describe, expect, test } from 'bun:test';
import { compactJournal } from '../../journal/compact';
import { openJournal, journalLimits } from '../../journal/index';
import type { JournalLimits, ReplayVerifier } from '../../journal/index';
import { MemoryJournalRegion } from '../../journal/__tests__/doubles';
import { commandProcessor } from '../../workbook-command/worker';
import { openWriter } from '../writer';
import { GEN_HEX, Supervisor, type WriteStep, book, concat, setA1, step } from './harness';

const JOURNAL = journalLimits(4096) as JournalLimits;

const kind = (w: WriteStep) => (w.confirm !== undefined && 'kind' in w.confirm ? w.confirm : null);

/** Writes a compound checkpoint of the current revision from a replay of the journal. */
async function checkpoint(s: Supervisor) {
  const opened = openWriter(book(), 1);
  if (!opened.ok) throw new Error(opened.refusal);
  const p = commandProcessor(opened.writer, GEN_HEX)!;
  for await (const item of s.journal.replay())
    if (item.kind === 'command') expect(await p.replay(item.payload, item)).toBe(true);
  const snapshot = p.snapshot()!;
  const image = opened.writer.checkpoint()!;
  p.close();
  const prefix = new Uint8Array(8);
  new DataView(prefix.buffer).setUint32(4, snapshot.byteLength);
  const body = concat([prefix, snapshot, image.bytes]);
  const made = await s.journal.checkpoint({
    revision: image.revision,
    declaredBytes: body.length,
    bytes: {
      async *[Symbol.asyncIterator]() {
        for (let at = 0; at < body.length; at += 1000) yield body.subarray(at, at + 1000);
      },
    },
  });
  expect(made.kind).toBe('durable');
}

/** Edit, checkpoint, undo of that edit, then a new edit that clears the redo entry. */
async function branched() {
  const s = await Supervisor.create();
  expect((await s.boot()).summary?.revision).toBe(1);
  expect(kind(await s.write(setA1(1, 1, 17)))).toMatchObject({ kind: 'confirmed', sequence: 4 });
  await checkpoint(s);
  expect(s.journal.state.pending).toMatchObject({ revision: 2, endSequence: 6 });
  expect(kind(await s.write(step('undo', 2, 2)))).toMatchObject({ sequence: 7, oldestSequence: 4 });
  const last = kind(await s.write(setA1(3, 3, 29)));
  expect(last).toMatchObject({ kind: 'confirmed', sequence: 8, oldestSequence: 8 });
  const oldest = (last as { oldestSequence: number }).oldestSequence;
  return { s, oldest, cells: await s.cells() };
}

/** A reboot from the journal opens at revision 4 with the same cells and receipts. */
async function reboots(s: Supervisor, cells: unknown) {
  await s.crash();
  expect((await s.boot()).summary?.revision).toBe(4);
  expect(await s.cells()).toEqual(cells);
  expect((await s.write(setA1(3, 3, 29))).reply).toMatchObject({ kind: 'duplicate' });
}

/** The fault control: reads every frame of the candidate and accepts any replay without a fault. */
const frameScan: ReplayVerifier = async (c) => {
  for await (const item of c.candidate.replay()) if (item.kind === 'failed') return false;
  return true;
};

describe('a checkpoint before an undo whose redo entry a later edit cleared', () => {
  test('the oldest retained entry admits it, but the replay refuses the promotion', async () => {
    const { s, oldest, cells } = await branched();
    expect(oldest).toBeGreaterThan(s.journal.state.pending!.endSequence);
    const size = s.region.size;
    expect(await s.journal.promote(oldest, s.verifier())).toEqual({
      kind: 'refused',
      reason: 'unverified',
    });
    expect(s.verifications).toBe(1);
    expect(s.region.size).toBe(size);
    expect(s.journal.state).toMatchObject({ base: { revision: 1 }, pending: { revision: 2 } });
    await reboots(s, cells);
  });

  test('the fault control: a frame scan accepts it and the promoted journal cannot open', async () => {
    const { s, oldest } = await branched();
    const copy = s.region.crashKeepAll();
    const reopened = await openJournal(copy, JOURNAL);
    if (!reopened.ok) throw new Error(reopened.reason);
    expect((await reopened.journal.promote(oldest, frameScan)).kind).toBe('durable');
    s.region = copy;
    s.journal = reopened.journal;
    s.bodyKind = 'compound';
    expect((await s.boot()).reply).toEqual({ ok: false, reason: 'invalid' });
  });

  test('compaction keeps the authoritative base, and its replay verifies the copy', async () => {
    const { s, oldest, cells } = await branched();
    expect((await s.journal.promote(oldest, s.verifier())).kind).toBe('refused');
    const source = s.journal;
    const refused = new MemoryJournalRegion(64 * 1024);
    expect(await compactJournal(source, refused, async () => false)).toEqual({
      ok: false,
      reason: 'verify',
    });
    expect([refused.size, source.state.closed]).toEqual([0, false]);
    const target = new MemoryJournalRegion(64 * 1024);
    const copy = await compactJournal(source, target, s.verifier());
    if (!copy.ok) throw new Error(copy.reason);
    expect(source.state.closed).toBe(true);
    expect(s.verifications).toBe(2);
    expect(copy.journal.state).toMatchObject({ revision: 4, base: { revision: 1 } });
    s.region = target;
    s.journal = copy.journal;
    await reboots(s, cells);
  });
});

describe('the control: history after the checkpoint only', () => {
  test('the replay verifies the promotion and the compaction, and the reboot opens', async () => {
    const s = await Supervisor.create();
    expect((await s.boot()).summary?.revision).toBe(1);
    expect(kind(await s.write(setA1(1, 1, 17)))?.kind).toBe('confirmed');
    await checkpoint(s);
    expect(kind(await s.write(setA1(2, 2, 23)))?.kind).toBe('confirmed');
    expect(kind(await s.write(setA1(3, 3, 29)))?.kind).toBe('confirmed');
    const cells = await s.cells();
    // The undo entry of the first edit predates the checkpoint.
    expect(await s.journal.promote(4, s.verifier())).toEqual({
      kind: 'refused',
      reason: 'retained',
    });
    expect(s.verifications).toBe(0);
    // Test shortcut: `null` gives up the older undo history; only edits follow the checkpoint.
    expect((await s.journal.promote(null, s.verifier())).kind).toBe('durable');
    expect(s.verifications).toBe(1);
    expect(s.journal.state.base.revision).toBe(2);
    s.bodyKind = 'compound';
    const before = s.region.size;
    const target = new MemoryJournalRegion(64 * 1024);
    const copy = await compactJournal(s.journal, target, s.verifier());
    if (!copy.ok) throw new Error(copy.reason);
    expect(target.size).toBeLessThan(before);
    s.region = target;
    s.journal = copy.journal;
    await reboots(s, cells);
  });
});
