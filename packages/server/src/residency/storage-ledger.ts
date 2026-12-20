/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Ownership of the fixed storage regions (design section 6, "Storage"). A region is reserved before
// any byte is written, charged until its bytes are zeroed, and handed to callers only through a
// scoped handle that the owner revokes. A transfer charges both regions until the copy is verified.
//
// Authority is a `Reservation`: region, owner and a generation that changes on every reservation. A
// stale reservation or handle never matches a later owner of the same region, even the same owner.
//
// Every operation pins each region that it touches for its whole duration, including verification.
// Release marks the region `releasing` synchronously, so a pinned operation stops at its next check,
// then waits until no operation pins the region, and only then zeroes and frees it. An operation
// checks its generation before every store mutation and between chunks.
//
// One handle at a time can hold the writer claim of a region. While it holds it, no other handle can
// append. A claim number is unique in the ledger, so a copy that knows an older claim is stale.
import { createHash } from 'node:crypto';
import type { RegionKind, RegionStore } from './region-store.ts';
import type { ResidencyReason } from './types.ts';

export type LedgerResult<T> =
  | { readonly ok: true; readonly value: T }
  | { readonly ok: false; readonly reason: ResidencyReason };

/** A byte range inside one region. */
export interface Extent {
  readonly offset: number;
  readonly length: number;
}

/** The authority over one reserved region. Opaque to callers. */
export interface Reservation {
  readonly kind: RegionKind;
  /** @internal */
  readonly region: number;
  /** @internal */
  readonly owner: number;
  /** @internal */
  readonly generation: number;
}

/** Scoped access to one owned region. Revoked when the owner releases the region or the scope ends. */
export interface RegionAccess {
  readonly kind: RegionKind;
  readonly capacity: number;
  /** Bytes written so far. Zero once the handle is revoked. */
  readonly size: number;
  readonly revoked: boolean;
  append(bytes: Uint8Array): Promise<LedgerResult<Extent>>;
  read(offset: number, length: number): Promise<LedgerResult<Uint8Array>>;
  /** Makes completed writes durable. */
  sync(): Promise<LedgerResult<void>>;
}

type RegionState = 'free' | 'owned' | 'releasing' | 'failed';

interface Slot {
  state: RegionState;
  owner: number;
  generation: number;
  /** Write cursor. */
  used: number;
  /** Highest byte that may be nonzero. Release zeroes up to here. */
  dirty: number;
  damaged: boolean;
  /** Lowest offset of a failed write. A rewind at or below it clears the damage. */
  damagedFrom: number;
  /** A rewind runs: no new handle is granted. */
  rewinding: boolean;
  handles: Set<Handle>;
  /** Operations that pin the region. Release waits until this set is empty. */
  ops: Set<Promise<unknown>>;
  /** The handle that holds the writer claim. Revocation drops the claim. */
  writer: Handle | null;
  /** The latest claim number of this reservation. Zero when nothing claimed it. */
  claim: number;
}

export interface LedgerCounters {
  readonly chargedBytes: number;
  readonly peakChargedBytes: number;
  readonly failedRegions: number;
  readonly bytesWritten: number;
  readonly bytesRead: number;
  readonly bytesCopied: number;
  readonly bytesZeroed: number;
  readonly releases: number;
  readonly storeFailures: number;
  readonly staleOperations: number;
  readonly rewinds: number;
}

const NONE = Number.MAX_SAFE_INTEGER;
const ownerOk = (owner: number) => Number.isSafeInteger(owner) && owner > 0;
const STALE = { ok: false, reason: 'stale-lease' } as const;
const FAILED = { ok: false, reason: 'store-failed' } as const;

export class StorageLedger {
  readonly store: RegionStore;
  readonly chunkBytes: number;
  readonly #slots: Slot[];
  readonly #zeros: Uint8Array;
  #rewinds = 0;
  #generation = 0;
  #peak = 0;
  #written = 0;
  #read = 0;
  #copied = 0;
  #zeroed = 0;
  #releases = 0;
  #failures = 0;
  #stale = 0;
  #claims = 0;

  constructor(store: RegionStore, chunkBytes: number) {
    if (!Number.isSafeInteger(chunkBytes) || chunkBytes <= 0)
      throw new RangeError('invalid chunk size');
    this.store = store;
    this.chunkBytes = chunkBytes;
    this.#zeros = new Uint8Array(chunkBytes);
    this.#slots = store.layout.regions.map(() => ({
      state: 'free' as RegionState,
      owner: 0,
      generation: 0,
      used: 0,
      dirty: 0,
      damaged: false,
      damagedFrom: NONE,
      rewinding: false,
      handles: new Set<Handle>(),
      ops: new Set<Promise<unknown>>(),
      writer: null,
      claim: 0,
    }));
  }

  /** Reserves a free region of the kind. Synchronous, so two callers cannot take the same region. */
  reserve(kind: RegionKind, owner: number): Reservation | null {
    if (!ownerOk(owner)) return null;
    const regions = this.store.layout.regions;
    for (let i = 0; i < regions.length; i++) {
      const slot = this.#slots[i];
      if (regions[i].kind === kind && slot.state === 'free') {
        slot.state = 'owned';
        slot.owner = owner;
        slot.generation = ++this.#generation;
        slot.used = 0;
        slot.dirty = 0;
        slot.damaged = false;
        slot.damagedFrom = NONE;
        slot.writer = null;
        slot.claim = 0;
        this.#peak = Math.max(this.#peak, this.chargedBytes());
        return Object.freeze({ kind, region: i, owner, generation: slot.generation });
      }
    }
    return null;
  }

  /** Free regions of the kind. */
  free(kind: RegionKind): number {
    let n = 0;
    this.store.layout.regions.forEach((r, i) => {
      if (r.kind === kind && this.#slots[i].state === 'free') n++;
    });
    return n;
  }

  /** True while the reservation still owns its region and no release started. */
  live(res: Reservation): boolean {
    const slot = this.#slots[res.region];
    return (
      slot !== undefined &&
      slot.state === 'owned' &&
      slot.owner === res.owner &&
      slot.generation === res.generation
    );
  }

  /** Bytes written into a live reservation, else zero. */
  used(res: Reservation): number {
    return this.live(res) ? this.#slots[res.region].used : 0;
  }

  capacity(res: Reservation): number {
    return this.store.layout.regions[res.region]?.length ?? 0;
  }

  /** Every region that is not free is charged, including one that is being zeroed or failed. */
  chargedBytes(): number {
    let sum = 0;
    this.store.layout.regions.forEach((r, i) => {
      if (this.#slots[i].state !== 'free') sum += r.length;
    });
    return sum;
  }

  /** A scoped handle for the reservation. The owner revokes it with `revoke`, or release revokes it. */
  access(res: Reservation): RegionAccess | null {
    if (!this.live(res) || this.#slots[res.region].rewinding) return null;
    const handle = new Handle(this, res);
    this.#slots[res.region].handles.add(handle);
    return handle;
  }

  /**
   * Gives the writer claim of the region to `access`. Refused when the handle is not a live handle
   * of this ledger (`handle-revoked`), when a live writer holds the claim (`session-busy`),
   * or when `expected` is a number other than the current claim (`stale-lease`). `expected: 0`
   * means that nothing claimed the region since its reservation. `null` takes the claim over.
   */
  claimWriter(access: RegionAccess, expected: number | null): LedgerResult<number> {
    if (!(access instanceof Handle) || access.revoked)
      return { ok: false, reason: 'handle-revoked' };
    const slot = this.#slots[access.res.region];
    if (!slot.handles.has(access) || slot.rewinding) return { ok: false, reason: 'handle-revoked' };
    // A second open can present the very same handle. It must not create
    // another owner. Only the current owner can renew its numbered claim.
    if (
      slot.writer !== null &&
      !slot.writer.revoked &&
      (slot.writer !== access || expected === null)
    ) {
      return { ok: false, reason: 'session-busy' };
    }
    if (expected !== null && expected !== slot.claim) return STALE;
    slot.claim = ++this.#claims;
    slot.writer = access;
    return { ok: true, value: slot.claim };
  }

  /** `rewind` for the handle that holds the writer claim. Keeps that handle, revokes the others. */
  rewindWriter(access: RegionAccess, size: number): Promise<LedgerResult<void>> {
    if (!(access instanceof Handle) || access.revoked) {
      return Promise.resolve({ ok: false, reason: 'handle-revoked' });
    }
    if (this.#slots[access.res.region].writer !== access) return Promise.resolve(STALE);
    return this.#rewind(access.res, size, access);
  }

  revoke(access: RegionAccess): void {
    if (access instanceof Handle) {
      access.revokeNow();
      this.#slots[access.res.region]?.handles.delete(access);
    }
  }

  /**
   * Revokes all handles, waits for every pinning operation, zeroes the bytes that may be nonzero and
   * frees the region. The region stays charged meanwhile. When zeroing fails, it stays charged as
   * failed and is never reused.
   */
  async release(res: Reservation): Promise<LedgerResult<void>> {
    if (!this.live(res)) return STALE;
    const slot = this.#slots[res.region];
    slot.state = 'releasing';
    for (const h of slot.handles) h.revokeNow();
    slot.handles.clear();
    slot.writer = null;
    while (slot.ops.size > 0) await Promise.allSettled([...slot.ops]);
    const length = slot.damaged ? this.store.layout.regions[res.region].length : slot.dirty;
    try {
      if (length > 0) {
        await this.store.zero(res.region, length);
        await this.store.sync();
      }
    } catch {
      slot.state = 'failed';
      this.#failures++;
      return FAILED;
    }
    this.#zeroed += length;
    this.#releases++;
    slot.state = 'free';
    slot.owner = 0;
    slot.used = 0;
    slot.dirty = 0;
    slot.damaged = false;
    slot.damagedFrom = NONE;
    return { ok: true, value: undefined };
  }

  /**
   * SHA-256 of an extent, read back from the store in bounded chunks. Pins the region. `stop` is
   * checked before each read: true ends the digest with `checkpoint-failed` and no further read.
   */
  digest(res: Reservation, extent: Extent, stop?: () => boolean): Promise<LedgerResult<string>> {
    return this.#pinned([res], () => this.#digest(res, extent, stop));
  }

  /**
   * Copies an extent into an empty target region in bounded chunks, makes it durable, reads the
   * target back and compares digests. Pins both regions until verification ends. The caller
   * releases the source only after the target is verified, and releases the target on failure.
   */
  transfer(from: Reservation, to: Reservation, extent: Extent): Promise<LedgerResult<string>> {
    return this.#pinned([from, to], async () => {
      if (from.owner !== to.owner) return STALE;
      if (!this.#inside(from, extent)) return { ok: false, reason: 'read-outside-region' };
      const target = this.#slots[to.region];
      if (target.used !== 0 || extent.length > this.capacity(to)) {
        return { ok: false, reason: 'checkpoint-too-large' };
      }
      const source = createHash('sha256');
      const buf = new Uint8Array(Math.min(this.chunkBytes, Math.max(1, extent.length)));
      try {
        for (let at = 0; at < extent.length;) {
          const n = Math.min(buf.byteLength, extent.length - at);
          const view = buf.subarray(0, n);
          if (!this.#both(from, to)) return this.#staleOp();
          await this.store.read(from.region, extent.offset + at, view);
          this.#read += n;
          source.update(view);
          // Check again after the read: a release may have started while it waited.
          if (!this.#both(from, to)) return this.#staleOp();
          target.used += n;
          target.dirty = Math.max(target.dirty, target.used);
          await this.store.write(to.region, at, view);
          this.#written += n;
          this.#copied += n;
          at += n;
        }
        if (!this.#both(from, to)) return this.#staleOp();
        await this.store.sync();
      } catch {
        if (this.live(to)) {
          target.damaged = true;
          target.damagedFrom = 0;
        }
        this.#failures++;
        return FAILED;
      }
      const expected = source.digest('hex');
      const actual = await this.#digest(to, { offset: 0, length: extent.length });
      if (!actual.ok) return actual;
      if (!this.#both(from, to)) return this.#staleOp();
      if (actual.value !== expected) return { ok: false, reason: 'transfer-verify-failed' };
      return { ok: true, value: expected };
    });
  }

  /**
   * Rolls the region back to `size` bytes: the bytes before `size` stay untouched, the bytes after
   * it are discarded. Revokes every handle of the region first and waits for operations that
   * started earlier, so no writer races the rollback. Then zeroes the discarded bytes in bounded
   * chunks. The cursor moves back even when zeroing fails, because a read never passes the cursor.
   * The "may be nonzero" bound shrinks only after the zeros are durable, so a later release still
   * zeroes any bytes that a failed rollback left behind. A failed write at or after `size` no
   * longer damages the region.
   */
  rewind(res: Reservation, size: number): Promise<LedgerResult<void>> {
    return this.#rewind(res, size, null);
  }

  #rewind(res: Reservation, size: number, keep: Handle | null): Promise<LedgerResult<void>> {
    if (!this.live(res)) return Promise.resolve(this.#staleOp());
    const slot = this.#slots[res.region];
    if (!Number.isSafeInteger(size) || size < 0 || size > slot.used || slot.rewinding) {
      return Promise.resolve({ ok: false, reason: 'invalid-argument' });
    }
    for (const h of slot.handles) if (h !== keep) h.revokeNow();
    slot.handles.clear();
    if (keep !== null) slot.handles.add(keep);
    slot.rewinding = true;
    const earlier = [...slot.ops];
    return this.#pinned([res], async () => {
      try {
        await Promise.allSettled(earlier);
        if (!this.live(res)) return this.#staleOp();
        const end = Math.max(slot.used, slot.dirty);
        slot.used = size;
        if (slot.damagedFrom >= size) {
          slot.damaged = false;
          slot.damagedFrom = NONE;
        }
        this.#rewinds++;
        try {
          for (let at = size; at < end;) {
            if (!this.live(res)) return this.#staleOp();
            const n = Math.min(this.#zeros.byteLength, end - at);
            await this.store.write(res.region, at, this.#zeros.subarray(0, n));
            at += n;
          }
          await this.store.sync();
          this.#zeroed += end - size;
          slot.dirty = size;
        } catch {
          this.#failures++;
        }
        return { ok: true, value: undefined };
      } finally {
        slot.rewinding = false;
      }
    });
  }

  counters(): LedgerCounters {
    let failed = 0;
    for (const s of this.#slots) if (s.state === 'failed') failed++;
    return {
      chargedBytes: this.chargedBytes(),
      peakChargedBytes: this.#peak,
      failedRegions: failed,
      bytesWritten: this.#written,
      bytesRead: this.#read,
      bytesCopied: this.#copied,
      bytesZeroed: this.#zeroed,
      releases: this.#releases,
      storeFailures: this.#failures,
      staleOperations: this.#stale,
      rewinds: this.#rewinds,
    };
  }

  /**
   * Runs an operation that pins every given region from its first check to its end. A stale
   * reservation is refused before anything is read or written.
   */
  #pinned<T>(
    regions: Reservation[],
    body: () => Promise<LedgerResult<T>>
  ): Promise<LedgerResult<T>> {
    for (const r of regions) if (!this.live(r)) return Promise.resolve(this.#staleOp());
    const op = body();
    const sets = regions.map((r) => this.#slots[r.region].ops);
    for (const s of sets) s.add(op);
    const done = () => {
      for (const s of sets) s.delete(op);
    };
    op.then(done, done);
    return op;
  }

  async #digest(
    res: Reservation,
    extent: Extent,
    stop?: () => boolean
  ): Promise<LedgerResult<string>> {
    if (!this.#inside(res, extent)) return { ok: false, reason: 'read-outside-region' };
    const hash = createHash('sha256');
    const buf = new Uint8Array(Math.min(this.chunkBytes, Math.max(1, extent.length)));
    try {
      for (let at = 0; at < extent.length;) {
        if (!this.live(res)) return this.#staleOp();
        if (stop !== undefined && stop()) return { ok: false, reason: 'checkpoint-failed' };
        const n = Math.min(buf.byteLength, extent.length - at);
        const view = buf.subarray(0, n);
        await this.store.read(res.region, extent.offset + at, view);
        this.#read += n;
        hash.update(view);
        at += n;
      }
    } catch {
      this.#failures++;
      return FAILED;
    }
    if (!this.live(res)) return this.#staleOp();
    return { ok: true, value: hash.digest('hex') };
  }

  #both(a: Reservation, b: Reservation): boolean {
    return this.live(a) && this.live(b);
  }

  #staleOp(): typeof STALE {
    this.#stale++;
    return STALE;
  }

  #inside(res: Reservation, extent: Extent): boolean {
    const used = this.used(res);
    return (
      typeof extent === 'object' &&
      extent !== null &&
      Number.isSafeInteger(extent.offset) &&
      Number.isSafeInteger(extent.length) &&
      extent.offset >= 0 &&
      extent.length >= 0 &&
      extent.offset <= used &&
      extent.length <= used - extent.offset
    );
  }

  /** @internal Handle operations. */
  handleAppend(h: Handle, bytes: Uint8Array): Promise<LedgerResult<Extent>> {
    if (h.revoked || !this.live(h.res))
      return Promise.resolve({ ok: false, reason: 'handle-revoked' });
    return this.#pinned([h.res], async () => {
      if (!(bytes instanceof Uint8Array)) return { ok: false, reason: 'invalid-argument' };
      if (bytes.byteLength > this.chunkBytes) return { ok: false, reason: 'chunk-too-large' };
      const slot = this.#slots[h.res.region];
      // Another handle holds the writer claim: this one may not write.
      if (slot.writer !== null && slot.writer !== h && !slot.writer.revoked) return STALE;
      if (slot.damaged) return FAILED;
      if (bytes.byteLength > this.capacity(h.res) - slot.used) {
        return { ok: false, reason: 'region-full' };
      }
      // Move the cursor before the write, so a concurrent append cannot overlap this one.
      const offset = slot.used;
      slot.used += bytes.byteLength;
      slot.dirty = Math.max(slot.dirty, slot.used);
      try {
        await this.store.write(h.res.region, offset, bytes);
      } catch {
        slot.damaged = true;
        slot.damagedFrom = Math.min(slot.damagedFrom, offset);
        this.#failures++;
        return FAILED;
      }
      this.#written += bytes.byteLength;
      return { ok: true, value: { offset, length: bytes.byteLength } };
    });
  }

  handleRead(h: Handle, offset: number, length: number): Promise<LedgerResult<Uint8Array>> {
    if (h.revoked || !this.live(h.res))
      return Promise.resolve({ ok: false, reason: 'handle-revoked' });
    return this.#pinned([h.res], async () => {
      if (!Number.isSafeInteger(length) || length > this.chunkBytes) {
        return { ok: false, reason: 'chunk-too-large' };
      }
      if (!this.#inside(h.res, { offset, length }))
        return { ok: false, reason: 'read-outside-region' };
      const into = new Uint8Array(length);
      try {
        await this.store.read(h.res.region, offset, into);
      } catch {
        this.#failures++;
        return FAILED;
      }
      this.#read += length;
      return { ok: true, value: into };
    });
  }

  handleSync(h: Handle): Promise<LedgerResult<void>> {
    if (h.revoked || !this.live(h.res))
      return Promise.resolve({ ok: false, reason: 'handle-revoked' });
    return this.#pinned([h.res], async () => {
      try {
        await this.store.sync();
      } catch {
        this.#failures++;
        return FAILED;
      }
      return { ok: true, value: undefined };
    });
  }
}

class Handle implements RegionAccess {
  readonly #ledger: StorageLedger;
  readonly res: Reservation;
  readonly kind: RegionKind;
  readonly capacity: number;
  #revoked = false;

  constructor(ledger: StorageLedger, res: Reservation) {
    this.#ledger = ledger;
    this.res = res;
    this.kind = res.kind;
    this.capacity = ledger.capacity(res);
  }

  get size(): number {
    return this.#revoked ? 0 : this.#ledger.used(this.res);
  }
  get revoked(): boolean {
    return this.#revoked || !this.#ledger.live(this.res);
  }
  revokeNow(): void {
    this.#revoked = true;
  }
  append(bytes: Uint8Array): Promise<LedgerResult<Extent>> {
    return this.#ledger.handleAppend(this, bytes);
  }
  read(offset: number, length: number): Promise<LedgerResult<Uint8Array>> {
    return this.#ledger.handleRead(this, offset, length);
  }
  sync(): Promise<LedgerResult<void>> {
    return this.#ledger.handleSync(this);
  }
}
