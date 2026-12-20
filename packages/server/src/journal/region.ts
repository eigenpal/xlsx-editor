/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The storage surface of the journal, and its adapter over residency storage (design section 6,
// "Storage"). The journal writes only through this interface: one writer, append-only, a sync as
// the commit point, and a rewind that drops the bytes after a size.
import type { LedgerResult, RegionAccess } from '../residency/storage-ledger.ts';

export interface JournalRegion {
  readonly capacity: number;
  /** Bytes written: the offset of the next append. */
  readonly size: number;
  /**
   * False when the region no longer holds the writer claim, as after a lease revocation. A region
   * without a claim leaves it undefined. Checked after every wait that precedes an irreversible
   * step, so a journal never writes or retires on a region that another writer can own now.
   */
  readonly bound?: boolean;
  /** Appends at `size`. A failure can leave part of the bytes written; the caller rewinds. */
  append(
    bytes: Uint8Array
  ): Promise<{ readonly ok: true; readonly offset: number } | { readonly ok: false }>;
  read(offset: number, length: number): Promise<Uint8Array | null>;
  /** Makes every completed append durable. */
  sync(): Promise<boolean>;
  /** Drops the bytes after `size`. */
  rewind(size: number): Promise<boolean>;
}

/**
 * The residency operations that the adapter needs, bound by the owner to one reservation: for
 * example `ledger.access(reservation)`, `ledger.revoke(access)` and `ledger.rewind(reservation, n)`.
 */
export interface ResidencyRegionPort {
  /** A new scoped handle, or `null` when the owner no longer holds the region. */
  access(): RegionAccess | null;
  revoke(access: RegionAccess): void;
  rewind(size: number): Promise<LedgerResult<void>>;
}

/**
 * A journal region over one residency region. A residency rewind revokes every handle of the
 * region, so the adapter takes a new handle for the next operation. A lost region reads as empty
 * with no capacity, and every operation on it fails.
 */
export function residencyRegion(port: ResidencyRegionPort): JournalRegion {
  let handle: RegionAccess | null = null;
  const current = (): RegionAccess | null => {
    if (handle !== null && !handle.revoked) return handle;
    if (handle !== null) port.revoke(handle);
    handle = port.access();
    return handle;
  };
  return {
    get capacity() {
      return current()?.capacity ?? 0;
    },
    get size() {
      return current()?.size ?? 0;
    },
    async append(bytes) {
      const h = current();
      if (h === null) return { ok: false };
      const r = await h.append(bytes);
      return r.ok ? { ok: true, offset: r.value.offset } : { ok: false };
    },
    async read(offset, length) {
      const h = current();
      if (h === null) return null;
      const r = await h.read(offset, length);
      return r.ok ? r.value : null;
    },
    async sync() {
      const h = current();
      return h !== null && (await h.sync()).ok;
    },
    async rewind(size) {
      if (handle !== null) port.revoke(handle);
      handle = null;
      return (await port.rewind(size)).ok;
    },
  };
}
