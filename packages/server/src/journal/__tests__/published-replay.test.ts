/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/

import { describe, expect, test } from 'bun:test';
import { compactStorage, createJournalStorage, openJournalStorage } from '../storage.ts';
import { collect, command, commandsOf, digestOf, toyImage, toyVerifier } from './doubles.ts';
import { init, ledgerFixture, limitsFor, storageOf, upload } from './lease-fixture.ts';

async function edited() {
  const f = ledgerFixture();
  const held = f.lease();
  const limits = limitsFor();
  const storage = storageOf(await createJournalStorage(f.ledger, held, limits, init()));
  const journal = storage.journal;
  expect(await journal.commit(command(1, 2, 'A1=17'))).toEqual({
    kind: 'durable',
    revision: 2,
    sequence: 4,
  });
  return { f, held, limits, storage, journal };
}

describe('one owner and one visible revision', () => {
  test('a second open cannot claim a live handle during compaction', async () => {
    const { f, held, limits, storage, journal } = await edited();
    const target = f.lease(f.reserve(1));
    const checked = Promise.withResolvers<boolean>();
    const release = Promise.withResolvers<void>();
    const pending = compactStorage(storage, f.ledger, target, async (candidate) => {
      const ok = await toyVerifier()(candidate);
      checked.resolve(ok);
      await release.promise;
      return ok;
    });
    const good = await checked.promise;
    const source = await openJournalStorage(
      f.ledger,
      held,
      limits,
      storage.replayInfo().durableBytes
    );
    release.resolve();
    const moved = storageOf(await pending);
    expect(good).toBe(true);
    expect(source).toEqual({ ok: false, reason: 'claimed' });
    expect((await journal.commit(command(2, 3, 'B2=29'))).kind).toBe('refused');
    expect((await moved.journal.fence(2)).kind).toBe('durable');
    expect((await moved.journal.commit(command(2, 3, 'B2=29', 2))).kind).toBe('durable');
    expect(commandsOf(await collect(moved.journal)).map((c) => c.text)).toEqual(['A1=17', 'B2=29']);
  });

  test('a lease can reuse the same read buffer for both ends', async () => {
    const { f, held, storage, journal } = await edited();
    f.ledger.revoke(held);
    const next = f.lease();
    const read = next.read.bind(next);
    const scratch = new Uint8Array(512);
    next.read = async (offset, length) => {
      const result = await read(offset, length);
      if (!result.ok) return result;
      scratch.set(result.value);
      return { ok: true, value: scratch.subarray(0, length) };
    };
    expect((await storage.rebind(next)).ok).toBe(true);
    expect((await journal.commit(command(2, 3, 'B2=29'))).kind).toBe('durable');
    expect(commandsOf(await collect(journal)).map((c) => c.text)).toEqual(['A1=17', 'B2=29']);
    expect(journal.lookup(1, digestOf('A1=17'))).toEqual({ kind: 'duplicate', revision: 2 });
  });

  for (const kind of ['edit', 'checkpoint', 'promote', 'fence'] as const) {
    test('replay and receipts share the published extent during ' + kind, async () => {
      const { storage, journal } = await edited();
      const body = await toyImage(journal);
      const checkpoint = () => journal.checkpoint({ revision: 2, ...upload(body) });
      if (kind === 'promote') expect((await checkpoint()).kind).toBe('durable');
      const read = () => ({
        info: storage.replayInfo(),
        digest: storage.durableDigest(),
        state: journal.state,
        receipt: journal.lookup(2, digestOf('B2=29')),
        items: journal.replay(),
      });
      const before = read();
      const action =
        kind === 'checkpoint'
          ? checkpoint()
          : kind === 'promote'
            ? journal.promote(null, toyVerifier())
            : kind === 'edit'
              ? journal.commit(command(2, 3, 'B2=29'))
              : journal.fence(2);
      const samples = [read()];
      // Observe each continuation, including the turns after the store has synced
      // and before the caller of the write can read its receipt.
      for (let i = 0; i < 120 && samples.at(-1)!.state.sequence === before.state.sequence; i++) {
        await Promise.resolve();
        samples.push(read());
      }
      expect((await action).kind).toBe('durable');
      const after = read();
      expect(after.state.sequence).toBeGreaterThan(before.state.sequence);
      for (const sample of samples) {
        const expected = sample.state.sequence === before.state.sequence ? before : after;
        expect(sample.info).toEqual(expected.info);
        expect(sample.state).toEqual(expected.state);
        expect(sample.receipt).toEqual(expected.receipt);
        if (sample.digest !== null) expect(expected.digest).toBe(sample.digest);
        const requests = [];
        for await (const item of sample.items)
          if (item.kind === 'command') requests.push(item.requestId);
        expect(requests.length).toBe(expected.info.replay.commands);
        expect(requests.includes(2)).toBe(expected.receipt.kind === 'duplicate');
      }
    });
  }
});
