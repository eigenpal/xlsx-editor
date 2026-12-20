/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A journal region over residency leases (design section 6, "Storage"). It writes through one
// `RegionAccess` that holds the writer claim of the region, and it can move to a new lease of the
// same region without a scan. It keeps a rolling SHA-256 of the durable extent [0, synced bytes):
// every appended byte goes into a staged hash, and a successful sync makes the staged hash the
// durable one. So the digest of the whole journal never needs a reread per edit.
import { createHash, type Hash } from 'node:crypto';
import type { LedgerResult, RegionAccess } from '../residency/storage-ledger.ts';
import { GENERATION_BYTES, HEADER_BYTES } from './frame.ts';
import type { JournalRegion } from './region.ts';

/** The two ledger calls that a journal writer needs. The owner passes the `StorageLedger`. */
export interface WriterLedger {
  claimWriter(access: RegionAccess, expected: number | null): LedgerResult<number>;
  rewindWriter(access: RegionAccess, size: number): Promise<LedgerResult<void>>;
}

/** The `open` frame: a header and the generation with the imported cache generation. */
export const HEAD_BYTES = HEADER_BYTES + GENERATION_BYTES + 8;
/** The bytes at the end of the durable extent that a rebind compares. */
export const TAIL_BYTES = 64;

export type ClaimFailure = 'claimed' | 'stale' | 'revoked';

export class LeaseRegion implements JournalRegion {
  readonly #ledger: WriterLedger;
  readonly #limit: number;
  #access: RegionAccess | null = null;
  #claim = 0;
  #capacity = 0;
  #durable: Hash = createHash('sha256');
  #staged: Hash = createHash('sha256');
  #synced = 0;
  #stagedSize = 0;
  /** The digest does not match the bytes: a rewind cut into durable bytes. A full pass fixes it. */
  #stale = false;
  #head: Uint8Array = new Uint8Array(0);
  #tail: Uint8Array = new Uint8Array(0);
  #stagedTail: Uint8Array = new Uint8Array(0);

  constructor(ledger: WriterLedger, limitBytes: number) {
    this.#ledger = ledger;
    this.#limit = limitBytes;
  }

  /** The journal never grows past the idle limit, so eviction can always move all of it. */
  get capacity(): number {
    return Math.min(this.#access?.capacity ?? this.#capacity, this.#limit);
  }

  /** The lease cursor while a live lease is bound, else the bytes this region wrote. */
  get size(): number {
    const access = this.#access;
    return access === null || access.revoked ? this.#stagedSize : access.size;
  }

  get bound(): boolean {
    return this.#access !== null && !this.#access.revoked;
  }

  get claim(): number {
    return this.#claim;
  }

  get synced(): number {
    return this.#synced;
  }

  get stale(): boolean {
    return this.#stale;
  }

  /** Lowercase hex SHA-256 of the durable extent, or `null` while the digest is stale. */
  digest(): string | null {
    return this.#stale ? null : this.#durable.copy().digest('hex');
  }

  /**
   * Takes the writer claim through `access`. `expected` is the last claim of this region (a
   * rebind), 0 for a region that nothing claimed (a restored region), or `null` (a takeover).
   */
  claimFor(access: RegionAccess, expected: number | null): number | ClaimFailure {
    const r = this.#ledger.claimWriter(access, expected);
    if (!r.ok) {
      return r.reason === 'session-busy'
        ? 'claimed'
        : r.reason === 'stale-lease'
          ? 'stale'
          : 'revoked';
    }
    return r.value;
  }

  /** Uses `access` from now on. The caller checked the claim and the bytes. */
  use(access: RegionAccess, claim: number): void {
    this.#access = access;
    this.#claim = claim;
    this.#capacity = access.capacity;
  }

  unbind(): void {
    this.#access = null;
  }

  /** The cached first and last durable bytes, which a rebind compares with the lease. */
  expected(): { readonly head: Uint8Array; readonly tail: Uint8Array } {
    return { head: this.#head, tail: this.#tail };
  }

  async append(input: Uint8Array) {
    const access = this.#access;
    if (access === null) return { ok: false } as const;
    // Own copy first: the digest and the cached bytes describe what was written, even when the
    // caller reuses its buffer during the append.
    const bytes = Uint8Array.from(input);
    const r = await access.append(bytes);
    if (!r.ok) return { ok: false } as const;
    this.#staged.update(bytes);
    if (this.#stagedSize < HEAD_BYTES) {
      this.#head = joinHead(this.#head, bytes);
    }
    this.#stagedSize += bytes.byteLength;
    this.#stagedTail = joinTail(this.#stagedTail, bytes);
    return { ok: true, offset: r.value.offset } as const;
  }

  async read(offset: number, length: number): Promise<Uint8Array | null> {
    const access = this.#access;
    if (access === null) return null;
    const r = await access.read(offset, length);
    return r.ok ? r.value : null;
  }

  async sync(): Promise<boolean> {
    const access = this.#access;
    if (access === null || !(await access.sync()).ok) return false;
    this.#durable = this.#staged.copy();
    this.#synced = this.#stagedSize;
    this.#tail = this.#stagedTail;
    return true;
  }

  async rewind(size: number): Promise<boolean> {
    const access = this.#access;
    if (access === null || !(await this.#ledger.rewindWriter(access, size)).ok) return false;
    if (size === this.#synced && !this.#stale) {
      this.#staged = this.#durable.copy();
      this.#stagedTail = this.#tail;
      this.#stagedSize = size;
    } else if (size === 0) {
      this.#reset();
    } else {
      this.#stale = true;
      this.#synced = Math.min(this.#synced, size);
      this.#stagedSize = size;
    }
    return true;
  }

  /**
   * Rebuilds the digest and the cached bytes from the region in one bounded pass. Used after an
   * open scan, never per edit. The region must hold only durable bytes.
   */
  async rehash(chunkBytes: number): Promise<boolean> {
    const access = this.#access;
    if (access === null) return false;
    const size = access.size;
    const hash = createHash('sha256');
    let head: Uint8Array = new Uint8Array(0);
    let tail: Uint8Array = new Uint8Array(0);
    for (let at = 0; at < size;) {
      const n = Math.min(chunkBytes, size - at);
      const r = await access.read(at, n);
      if (!r.ok || r.value.byteLength !== n) return false;
      hash.update(r.value);
      if (at < HEAD_BYTES) head = joinHead(head, r.value);
      tail = joinTail(tail, r.value);
      at += n;
    }
    if (access.size !== size) return false;
    this.#durable = hash;
    this.#staged = hash.copy();
    this.#synced = size;
    this.#stagedSize = size;
    this.#head = head;
    this.#tail = tail;
    this.#stagedTail = tail;
    this.#stale = false;
    return true;
  }

  #reset(): void {
    this.#durable = createHash('sha256');
    this.#staged = createHash('sha256');
    this.#synced = 0;
    this.#stagedSize = 0;
    this.#stale = false;
    this.#head = new Uint8Array(0);
    this.#tail = new Uint8Array(0);
    this.#stagedTail = new Uint8Array(0);
  }
}

function joinHead(head: Uint8Array, bytes: Uint8Array): Uint8Array {
  const n = Math.min(HEAD_BYTES - head.byteLength, bytes.byteLength);
  const out = new Uint8Array(head.byteLength + n);
  out.set(head, 0);
  out.set(bytes.subarray(0, n), head.byteLength);
  return out;
}

function joinTail(tail: Uint8Array, bytes: Uint8Array): Uint8Array {
  // A copy, never `slice`: a `Buffer` from a read would give a view of the reader's memory.
  if (bytes.byteLength >= TAIL_BYTES) return Uint8Array.from(bytes.subarray(-TAIL_BYTES));
  const keep = Math.min(tail.byteLength, TAIL_BYTES - bytes.byteLength);
  const out = new Uint8Array(keep + bytes.byteLength);
  out.set(tail.subarray(tail.byteLength - keep), 0);
  out.set(bytes, keep);
  return out;
}
