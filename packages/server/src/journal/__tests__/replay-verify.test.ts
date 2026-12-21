/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Replay verification before a promotion and before a compaction retires its source. Synthetic
// opaque bytes in memory; the toy worker of `doubles.ts` is the trusted in-process replay.
import { describe, expect, test } from 'bun:test';
import { compactJournal } from '../compact.ts';
import { createJournal, openJournal } from '../journal.ts';
import type { ReplayCandidate, ReplayItem, ReplayVerifier } from '../types.ts';
import {
  baseOf,
  bytesOf,
  collect,
  command,
  commandsOf,
  generation,
  journalOf,
  limits,
  MemoryJournalRegion,
  stream,
  toyImage,
  toyVerifier,
} from './doubles.ts';

const L = limits();
const BASE = bytesOf(1500, 3);

/** A journal with three commands, a checkpoint at revision 4, and one command after it. */
async function pendingJournal(image?: Uint8Array) {
  const region = new MemoryJournalRegion(16384);
  const journal = journalOf(
    await createJournal(region, L, {
      generation: generation(),
      writerToken: 1,
      base: { declaredBytes: BASE.byteLength, bytes: stream(BASE).iterable },
    })
  );
  for (let id = 1; id <= 3; id++)
    expect((await journal.commit(command(id, id + 1))).kind).toBe('durable');
  const body = image ?? (await toyImage(journal, 600));
  const cp = await journal.checkpoint({
    revision: 4,
    declaredBytes: body.byteLength,
    bytes: stream(body).iterable,
  });
  expect(cp.kind).toBe('durable');
  expect((await journal.commit(command(4, 5))).kind).toBe('durable');
  return { region, journal, body };
}

/** The state that must stay unchanged after a refused promotion. */
async function unchanged(
  region: MemoryJournalRegion,
  journal: Awaited<ReturnType<typeof pendingJournal>>['journal'],
  size: number
) {
  expect(region.size).toBe(size);
  expect(journal.state).toMatchObject({
    closed: false,
    base: { revision: 1 },
    pending: { revision: 4, bodyBytes: 600 },
  });
  const items = await collect(journal);
  expect(baseOf(items)).toEqual(BASE);
  expect(commandsOf(items).map((c) => c.requestId)).toEqual([1, 2, 3, 4]);
  expect(journalOf(await openJournal(region, L)).state).toEqual(journal.state);
}

async function drain(items: AsyncIterable<ReplayItem>): Promise<ReplayItem[]> {
  const out: ReplayItem[] = [];
  for await (const item of items) out.push(item);
  return out;
}

describe('promotion: the source stays authoritative until a replay verifies the candidate', () => {
  test('the control: a checkpoint that holds the state promotes after the toy replay', async () => {
    const { region, journal, body } = await pendingJournal();
    const verify = toyVerifier();
    expect((await journal.promote(journal.state.sequence, verify)).kind).toBe('durable');
    expect(verify.seen).toHaveLength(1);
    const after = await collect(journal);
    expect(baseOf(after)).toEqual(body);
    expect(commandsOf(after).map((c) => c.requestId)).toEqual([4]);
    expect(journalOf(await openJournal(region, L)).state.base).toMatchObject({ revision: 4 });
  });

  test('a checkpoint that does not hold the state is refused and nothing is written', async () => {
    // Scanning frames cannot see this: the frames and the body digest are all valid.
    const { region, journal } = await pendingJournal(bytesOf(600, 21));
    const size = region.size;
    const refusals = journal.counters().refusals;
    expect(await journal.promote(journal.state.sequence, toyVerifier())).toEqual({
      kind: 'refused',
      reason: 'unverified',
    });
    expect(journal.counters()).toMatchObject({ refusals: refusals + 1, promotions: 0 });
    await unchanged(region, journal, size);
  });

  const answers: [string, ReplayVerifier][] = [
    ['false', async () => false],
    ['a truthy number', async () => 1 as unknown as boolean],
    ['the string true', async () => 'true' as unknown as boolean],
    ['an object', async () => ({}) as unknown as boolean],
    ['a rejection', () => Promise.reject(new Error('worker lost'))],
    [
      'a throw',
      () => {
        throw new Error('no worker');
      },
    ],
  ];
  for (const [name, verify] of answers)
    test(`${name} from the verifier refuses the promotion`, async () => {
      const { region, journal } = await pendingJournal();
      const size = region.size;
      expect(await journal.promote(journal.state.sequence, verify)).toEqual({
        kind: 'refused',
        reason: 'unverified',
      });
      await unchanged(region, journal, size);
    });

  test('a missing verifier is refused before any replay', async () => {
    const { region, journal } = await pendingJournal();
    const size = region.size;
    for (const v of [undefined, null, true, 'true'])
      expect(await journal.promote(journal.state.sequence, v as never)).toEqual({
        kind: 'refused',
        reason: 'invalid',
      });
    await unchanged(region, journal, size);
  });

  test('the retained check and the capacity check run before the verifier', async () => {
    const { journal } = await pendingJournal();
    const verify = toyVerifier();
    const pending = journal.state.pending!;
    expect(await journal.promote(pending.endSequence, verify)).toEqual({
      kind: 'refused',
      reason: 'retained',
    });
    expect(verify.seen).toEqual([]);
  });

  test('the plans give numbers only, and each replay runs once and ends at the answer', async () => {
    const { journal } = await pendingJournal();
    const kept: ReplayCandidate[] = [];
    const partial: AsyncIterator<ReplayItem>[] = [];
    const verify: ReplayVerifier = async (c) => {
      kept.push(c);
      const first = await drain(c.candidate.replay());
      expect(first.some((i) => i.kind === 'failed')).toBe(false);
      expect(await drain(c.candidate.replay())).toEqual([{ kind: 'failed', reason: 'closed' }]);
      const it = c.source.replay()[Symbol.asyncIterator]();
      expect((await it.next()).value).toMatchObject({ kind: 'base', revision: 1 });
      partial.push(it);
      return true;
    };
    expect((await journal.promote(journal.state.sequence, verify)).kind).toBe('durable');
    const c = kept[0]!;
    expect(Object.isFrozen(c) && Object.isFrozen(c.source) && Object.isFrozen(c.candidate)).toBe(
      true
    );
    expect(c).toMatchObject({ purpose: 'promote', revision: 5, sequence: 9 });
    expect(c.source).toMatchObject({ origin: 'upload', base: { revision: 1 }, commands: 4 });
    expect(c.candidate).toMatchObject({
      origin: 'promoted',
      base: { revision: 4, bodyBytes: 600 },
      commands: 1,
    });
    expect(c.candidate.bytes).toBeLessThan(c.source.bytes);
    expect(c.source.bytes).toBeGreaterThan(BASE.byteLength);
    // After the answer, a replay that the verifier kept gives only `closed`.
    expect((await partial[0]!.next()).value).toEqual({ kind: 'failed', reason: 'closed' });
    expect(await drain(c.source.replay())).toEqual([{ kind: 'failed', reason: 'closed' }]);
  });

  test('the journal is busy while the verifier runs', async () => {
    const { journal } = await pendingJournal();
    const verify: ReplayVerifier = async (c) => {
      expect(await journal.commit(command(5, 6))).toEqual({ kind: 'refused', reason: 'busy' });
      expect(await journal.fence(2)).toEqual({ kind: 'refused', reason: 'busy' });
      return toyVerifier()(c);
    };
    expect((await journal.promote(journal.state.sequence, verify)).kind).toBe('durable');
    expect((await journal.commit(command(5, 6))).kind).toBe('durable');
  });

  test('a region that changes during the verifier closes the journal and writes no promotion', async () => {
    const { region, journal } = await pendingJournal();
    const verify: ReplayVerifier = async (c) => {
      await region.append(Uint8Array.of(1, 2, 3));
      return toyVerifier()(c);
    };
    expect(await journal.promote(journal.state.sequence, verify)).toEqual({
      kind: 'refused',
      reason: 'closed',
    });
    expect(journal.state.closed).toBe(true);
    expect(journal.counters().promotions).toBe(0);
  });
});

describe('compaction: the source retires only after a replay verifies the copy', () => {
  test('a verifier that does not answer true keeps the source and empties the target', async () => {
    const { journal } = await pendingJournal();
    const before = journal.state;
    for (const verify of [
      async () => false,
      () => Promise.reject(new Error('x')),
    ] as ReplayVerifier[]) {
      const target = new MemoryJournalRegion(16384);
      expect(await compactJournal(journal, target, verify)).toEqual({
        ok: false,
        reason: 'verify',
      });
      expect(target.size).toBe(0);
      expect(journal.state).toEqual(before);
    }
    expect(
      await compactJournal(journal, new MemoryJournalRegion(16384), undefined as never)
    ).toEqual({ ok: false, reason: 'invalid' });
    expect((await journal.commit(command(5, 6))).kind).toBe('durable');
  });

  test('the candidate replay reads the copy, not the source', async () => {
    const { journal } = await pendingJournal();
    const target = new MemoryJournalRegion(16384);
    const toy = toyVerifier();
    // The copy passed its scan; its storage then fails, so only a replay of the copy can see it.
    const verify: ReplayVerifier = (c) => {
      target.failReads = true;
      return toy(c);
    };
    expect(await compactJournal(journal, target, verify)).toEqual({ ok: false, reason: 'verify' });
    expect([target.size, journal.state.closed]).toEqual([0, false]);
  });

  test('the control: the toy replay of the copy retires the source', async () => {
    const { journal } = await pendingJournal();
    const verify = toyVerifier();
    const target = new MemoryJournalRegion(16384);
    const copy = journalOf(await compactJournal(journal, target, verify));
    expect(journal.state.closed).toBe(true);
    expect(verify.seen.map((c) => [c.purpose, c.revision, c.sequence])).toEqual([
      ['compact', 5, journal.state.sequence],
    ]);
    expect(verify.seen[0]?.candidate.base).toEqual(verify.seen[0]?.source.base);
    expect(baseOf(await collect(copy))).toEqual(BASE);
  });
});
