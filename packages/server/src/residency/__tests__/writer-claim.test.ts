/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The single-writer claim of a region and the writer rewind (design section 6, "Storage").
// Synthetic bytes in the in-memory region store only.
import { describe, expect, test } from 'bun:test';
import { layoutFor } from '../region-store.ts';
import { StorageLedger } from '../storage-ledger.ts';
import { MemoryRegionStore, tinyProfile } from './doubles.ts';

function setup() {
  const profile = tinyProfile();
  const store = new MemoryRegionStore(layoutFor(profile));
  const ledger = new StorageLedger(store, profile.ioChunkBytes);
  const res = ledger.reserve('active', 1);
  if (res === null) throw new Error('no region');
  const open = () => {
    const a = ledger.access(res);
    if (a === null) throw new Error('no access');
    return a;
  };
  return { store, ledger, res, open };
}

describe('writer claim', () => {
  test('one live handle writes; the others are refused before any byte', async () => {
    const { ledger, open } = setup();
    const a = open();
    const b = open();
    const claim = ledger.claimWriter(a, 0);
    expect(claim.ok).toBe(true);
    expect(ledger.claimWriter(b, null)).toEqual({ ok: false, reason: 'session-busy' });
    expect(await b.append(new Uint8Array(8))).toEqual({ ok: false, reason: 'stale-lease' });
    expect(b.size).toBe(0);
    expect((await a.append(new Uint8Array(8))).ok).toBe(true);
    // Reads stay open to every handle.
    expect((await b.read(0, 8)).ok).toBe(true);
  });

  test('revocation drops the claim; only the last claim number can claim again', async () => {
    const { ledger, open } = setup();
    const a = open();
    const first = ledger.claimWriter(a, null);
    if (!first.ok) throw new Error('claim');
    ledger.revoke(a);
    const b = open();
    expect(ledger.claimWriter(b, first.value + 99)).toEqual({ ok: false, reason: 'stale-lease' });
    expect(ledger.claimWriter(b, 0)).toEqual({ ok: false, reason: 'stale-lease' });
    const second = ledger.claimWriter(b, first.value);
    expect(second.ok && second.value > first.value).toBe(true);
    // A copy that still knows the first claim is stale now.
    const c = open();
    ledger.revoke(b);
    expect(ledger.claimWriter(c, first.value)).toEqual({ ok: false, reason: 'stale-lease' });
    expect(ledger.claimWriter(open(), null).ok).toBe(true);
  });

  test('a revoked handle, a foreign handle and a released region cannot claim', async () => {
    const { ledger, res, open } = setup();
    const a = open();
    ledger.revoke(a);
    expect(ledger.claimWriter(a, null)).toEqual({ ok: false, reason: 'handle-revoked' });
    const other = setup();
    expect(other.ledger.claimWriter(open(), null)).toEqual({ ok: false, reason: 'handle-revoked' });
    const b = open();
    await ledger.release(res);
    expect(ledger.claimWriter(b, null)).toEqual({ ok: false, reason: 'handle-revoked' });
  });

  test('a new reservation starts unclaimed', async () => {
    const { ledger, res, open } = setup();
    expect(ledger.claimWriter(open(), null).ok).toBe(true);
    await ledger.release(res);
    const again = ledger.reserve('active', 1);
    if (again === null) throw new Error('no region');
    const a = ledger.access(again);
    if (a === null) throw new Error('no access');
    expect(ledger.claimWriter(a, 0).ok).toBe(true);
  });
});

describe('writer rewind', () => {
  test('keeps the writer handle, revokes the others, and zeroes the tail', async () => {
    const { store, ledger, res, open } = setup();
    const a = open();
    const b = open();
    if (!ledger.claimWriter(a, null).ok) throw new Error('claim');
    await a.append(new Uint8Array(16).fill(5));
    await a.append(new Uint8Array(16).fill(6));
    expect(await ledger.rewindWriter(a, 16)).toEqual({ ok: true, value: undefined });
    expect(a.revoked).toBe(false);
    expect(b.revoked).toBe(true);
    expect(a.size).toBe(16);
    const tail = await a.read(16, 16);
    expect(tail.ok).toBe(false);
    expect(store.bytes.subarray(store.layout.regions[res.region].start + 16).slice(0, 16)).toEqual(
      new Uint8Array(16)
    );
    expect((await a.append(new Uint8Array(4))).ok).toBe(true);
  });

  test('only the claimed writer can rewind', async () => {
    const { ledger, open } = setup();
    const a = open();
    expect(await ledger.rewindWriter(a, 0)).toEqual({ ok: false, reason: 'stale-lease' });
    if (!ledger.claimWriter(a, null).ok) throw new Error('claim');
    const b = open();
    expect(await ledger.rewindWriter(b, 0)).toEqual({ ok: false, reason: 'stale-lease' });
    ledger.revoke(a);
    expect(await ledger.rewindWriter(a, 0)).toEqual({ ok: false, reason: 'handle-revoked' });
  });
});
