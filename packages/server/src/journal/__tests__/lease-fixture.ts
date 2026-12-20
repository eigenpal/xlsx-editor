/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A small residency ledger for the journal storage tests: 8 KiB active regions, 4 KiB idle
// regions, 512-byte I/O. The store adds one bounded fault control: the next sync fails.
import { layoutFor } from '../../residency/region-store.ts';
import type { RegionAccess } from '../../residency/storage-ledger.ts';
import { StorageLedger } from '../../residency/storage-ledger.ts';
import { MemoryRegionStore, tinyProfile } from '../../residency/__tests__/doubles.ts';
import { storageLimits, type StorageLimits, type StorageResult } from '../storage.ts';
import type { JournalStorage } from '../storage.ts';
import { bytesOf, generation, stream } from './doubles.ts';

export class FaultStore extends MemoryRegionStore {
  failNextSync = false;
  override async sync(): Promise<void> {
    if (this.failNextSync) {
      this.failNextSync = false;
      throw new Error('injected sync failure');
    }
    return super.sync();
  }
}

export const PROFILE = tinyProfile({
  activeStorageBytes: 8192,
  idleStorageBytes: 4096,
  ioChunkBytes: 512,
  totalStorageBytes: 36864,
});

export function limitsFor(idle = PROFILE.idleStorageBytes): StorageLimits {
  const l = storageLimits(PROFILE.ioChunkBytes, idle, { receiptLimit: 4 });
  if (l === null) throw new Error('limits');
  return l;
}

/** A ledger with no region reserved. */
export function emptyLedger() {
  const store = new FaultStore(layoutFor(PROFILE));
  return { store, ledger: new StorageLedger(store, PROFILE.ioChunkBytes) };
}

export function ledgerFixture() {
  const { store, ledger } = emptyLedger();
  const reserve = (owner = 1) => {
    const res = ledger.reserve('active', owner);
    if (res === null) throw new Error('no region');
    return res;
  };
  const res = reserve();
  const lease = (r = res): RegionAccess => {
    const a = ledger.access(r);
    if (a === null) throw new Error('no access');
    return a;
  };
  return { store, ledger, res, reserve, lease };
}

export const UPLOAD = bytesOf(1500, 11);

export function upload(bytes = UPLOAD, sizes: readonly number[] = [700]) {
  return { declaredBytes: bytes.byteLength, bytes: stream(bytes, sizes).iterable };
}

export function storageOf(r: StorageResult): JournalStorage {
  if (!r.ok) throw new Error(`storage refused: ${r.reason}`);
  return r.storage;
}

export const init = (writerToken = 1, bytes = UPLOAD) => ({
  generation: generation(),
  writerToken,
  upload: upload(bytes),
});
