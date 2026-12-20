/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A compaction or a promotion must not retire or write after its source or its replacement
// changed hands during a wait. Small residency ledgers and in-memory regions; the toy worker of
// `doubles.ts` is the trusted replay. The races step across every microtask of a compaction.
import { describe, expect, test } from 'bun:test';
import { compactJournal } from '../compact.ts';
import { createJournal } from '../journal.ts';
import { compactStorage, createJournalStorage, openJournalStorage } from '../storage.ts';
import type { ReplayVerifier } from '../types.ts';
import {
  collect,
  command,
  commandsOf,
  digestOf,
  generation,
  journalOf,
  limits,
  MemoryJournalRegion,
  stream,
  toyImage,
  toyVerifier,
} from './doubles.ts';
import { init, ledgerFixture, limitsFor, storageOf, UPLOAD } from './lease-fixture.ts';

const L = limitsFor();

/** A storage with one durable command, and an empty target lease. */
async function source() {
  const f = ledgerFixture();
  const held = f.lease();
  const storage = storageOf(await createJournalStorage(f.ledger, held, L, init()));
  expect((await storage.journal.commit(command(1, 2, 'A1=17'))).kind).toBe('durable');
  const target = f.lease(f.reserve(2));
  return { f, held, storage, target, durable: storage.replayInfo().durableBytes };
}

/** A verifier that answers only after `release`, with the toy replay's answer. */
function held() {
  const checked = Promise.withResolvers<boolean>();
  const release = Promise.withResolvers<void>();
  const verify: ReplayVerifier = async (c) => {
    const ok = await toyVerifier()(c);
    checked.resolve(ok);
    await release.promise;
    return ok;
  };
  return { verify, checked: checked.promise, release: () => release.resolve() };
}

describe('compaction: the source must still own its region when it retires', () => {
  test('a takeover while the verifier runs refuses the copy and keeps the new owner whole', async () => {
    const s = await source();
    const v = held();
    const pending = compactStorage(s.storage, s.f.ledger, s.target, v.verify);
    expect(await v.checked).toBe(true);
    s.f.ledger.revoke(s.held);
    const fresh = storageOf(await openJournalStorage(s.f.ledger, s.f.lease(), L, s.durable));
    expect((await fresh.journal.fence(2)).kind).toBe('durable');
    expect((await fresh.journal.commit(command(2, 3, 'A1=29', 2))).kind).toBe('durable');
    v.release();
    expect(await pending).toEqual({ ok: false, reason: 'closed' });
    // The source journal was not retired, and the target holds no stale copy.
    expect(s.storage.journal.state.closed).toBe(false);
    expect(s.target.size).toBe(0);
    expect(commandsOf(await collect(fresh.journal)).map((c) => c.requestId)).toEqual([1, 2]);
    expect(fresh.journal.lookup(2, digestOf('A1=29'))).toEqual({ kind: 'duplicate', revision: 3 });
  });

  test('a revoked source lease alone refuses the copy', async () => {
    const s = await source();
    const v = held();
    const pending = compactStorage(s.storage, s.f.ledger, s.target, v.verify);
    await v.checked;
    s.f.ledger.revoke(s.held);
    v.release();
    expect(await pending).toEqual({ ok: false, reason: 'closed' });
    expect(s.target.size).toBe(0);
  });

  test('an unbound source refuses the copy', async () => {
    const s = await source();
    const v = held();
    const pending = compactStorage(s.storage, s.f.ledger, s.target, v.verify);
    await v.checked;
    s.storage.unbind();
    v.release();
    expect(await pending).toEqual({ ok: false, reason: 'closed' });
  });

  test('a revoked target lease refuses the copy and keeps the source writable', async () => {
    const s = await source();
    const v = held();
    const pending = compactStorage(s.storage, s.f.ledger, s.target, v.verify);
    await v.checked;
    s.f.ledger.revoke(s.target);
    v.release();
    expect(await pending).toEqual({ ok: false, reason: 'verify' });
    expect(s.storage.bound).toBe(true);
    expect(s.storage.journal.state.closed).toBe(false);
    expect((await s.storage.journal.commit(command(2, 3, 'A1=29'))).kind).toBe('durable');
  });

  test('the control: with no change during the wait the copy retires the source', async () => {
    const s = await source();
    const v = held();
    const pending = compactStorage(s.storage, s.f.ledger, s.target, v.verify);
    await v.checked;
    v.release();
    const moved = storageOf(await pending);
    expect(s.storage.bound).toBe(false);
    expect(s.storage.journal.state.closed).toBe(true);
    expect(moved.bound).toBe(true);
    expect(moved.journal.lookup(1, digestOf('A1=17'))).toEqual({ kind: 'duplicate', revision: 2 });
  });

  // Steps the revocation across every microtask of the compaction. At each step either the source
  // retired before the revocation and the copy is the journal, or nothing retired.
  for (const victim of ['source', 'target'] as const)
    test(`a revocation of the ${victim} lease at any wait never leaves a stale retirement`, async () => {
      const outcomes = new Set<string>();
      for (let gap = 0; gap < 2000; gap++) {
        const s = await source();
        let settled = false;
        const pending = compactStorage(s.storage, s.f.ledger, s.target, toyVerifier()).finally(
          () => {
            settled = true;
          }
        );
        for (let i = 0; i < gap && !settled; i++) await Promise.resolve();
        const retiredFirst = s.storage.journal.state.closed;
        s.f.ledger.revoke(victim === 'source' ? s.held : s.target);
        const r = await pending;
        if (r.ok) {
          expect(retiredFirst).toBe(true);
          outcomes.add('retired');
        } else {
          expect(s.storage.journal.state.closed).toBe(false);
          outcomes.add(r.reason);
        }
        if (settled && retiredFirst) break;
      }
      expect(outcomes.has('retired')).toBe(true);
      expect([...outcomes].some((o) => o !== 'retired')).toBe(true);
    });
});

describe('compaction over plain regions: the last check sees every change', () => {
  async function plain() {
    const region = new MemoryJournalRegion(16384);
    const journal = journalOf(
      await createJournal(region, limits(), {
        generation: generation(),
        writerToken: 1,
        base: { declaredBytes: UPLOAD.byteLength, bytes: stream(UPLOAD).iterable },
      })
    );
    expect((await journal.commit(command(1, 2))).kind).toBe('durable');
    return { region, journal };
  }

  test('a foreign append to the source region during the verifier refuses the copy', async () => {
    const { region, journal } = await plain();
    const target = new MemoryJournalRegion(16384);
    const verify: ReplayVerifier = async (c) => {
      const ok = await toyVerifier()(c);
      await region.append(Uint8Array.of(9));
      return ok;
    };
    expect(await compactJournal(journal, target, verify)).toEqual({ ok: false, reason: 'closed' });
    expect(target.size).toBe(0);
  });

  test('a foreign append to the target during the verifier refuses the copy', async () => {
    const { journal } = await plain();
    const target = new MemoryJournalRegion(16384);
    const verify: ReplayVerifier = async (c) => {
      const ok = await toyVerifier()(c);
      await target.append(Uint8Array.of(9));
      return ok;
    };
    expect(await compactJournal(journal, target, verify)).toEqual({ ok: false, reason: 'verify' });
    expect(journal.state.closed).toBe(false);
    expect((await journal.commit(command(2, 3))).kind).toBe('durable');
  });
});

describe('promotion: no promotion frame after the lease was revoked', () => {
  test('a revocation while the verifier runs refuses the promotion and writes nothing', async () => {
    const s = await source();
    const image = await toyImage(s.storage.journal, 400);
    const cp = await s.storage.journal.checkpoint({
      revision: 2,
      declaredBytes: 400,
      bytes: stream(image).iterable,
    });
    expect(cp.kind).toBe('durable');
    expect((await s.storage.journal.commit(command(2, 3))).kind).toBe('durable');
    const durable = s.storage.replayInfo().durableBytes;
    const v = held();
    const pending = s.storage.journal.promote(null, v.verify);
    expect(await v.checked).toBe(true);
    s.f.ledger.revoke(s.held);
    v.release();
    expect(await pending).toEqual({ kind: 'refused', reason: 'unbound' });
    const fresh = storageOf(await openJournalStorage(s.f.ledger, s.f.lease(), L, durable));
    expect(fresh.replayInfo()).toMatchObject({
      durableBytes: durable,
      base: { revision: 1 },
      pending: { revision: 2 },
    });
  });
});
