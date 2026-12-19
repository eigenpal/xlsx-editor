/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The one temporary save slot (design section 6, "Storage": "Always reserve one save slot.
// Serialize saves. Reject a save before writing if its output bound exceeds 1 GiB."). The bound is
// checked before the request queues. The queue has a fixed length. Release zeroes the slot before
// the next save receives it.
import type {
  Extent,
  LedgerResult,
  RegionAccess,
  Reservation,
  StorageLedger,
} from './storage-ledger.ts';

export interface SaveGrant {
  /** Write access to the save slot, revoked at release. */
  readonly access: RegionAccess;
  readonly outputBoundBytes: number;
}

interface Waiter {
  readonly owner: number;
  readonly outputBoundBytes: number;
  readonly resolve: (result: LedgerResult<SaveGrant>) => void;
}

export class SaveSlot {
  readonly #ledger: StorageLedger;
  readonly #maxQueued: number;
  readonly #capacity: number;
  readonly #queue: Waiter[] = [];
  #holder: {
    owner: number;
    reservation: Reservation;
    grant: SaveGrant;
    inner: RegionAccess;
  } | null = null;
  #busy = false;

  constructor(ledger: StorageLedger, maxQueued: number) {
    const slot = ledger.store.layout.regions.find((r) => r.kind === 'save');
    if (slot === undefined) throw new RangeError('layout has no save slot');
    this.#ledger = ledger;
    this.#maxQueued = maxQueued;
    this.#capacity = slot.length;
  }

  get capacity(): number {
    return this.#capacity;
  }

  /** True when the owner holds the slot or waits for it. */
  involves(owner: number): boolean {
    return this.#holder?.owner === owner || this.#queue.some((w) => w.owner === owner);
  }

  queuedCount(): number {
    return this.#queue.length;
  }

  /**
   * Refuses an oversized bound and a full queue before anything queues or is written. Resolves with
   * the grant when the slot is free. One owner can hold or wait for one save at a time.
   * `onQueued` runs synchronously when the request has to wait.
   */
  acquire(
    owner: number,
    outputBoundBytes: number,
    onQueued?: () => void
  ): Promise<LedgerResult<SaveGrant>> {
    if (!Number.isSafeInteger(outputBoundBytes) || outputBoundBytes <= 0) {
      return Promise.resolve({ ok: false, reason: 'invalid-argument' });
    }
    if (outputBoundBytes > this.#capacity)
      return Promise.resolve({ ok: false, reason: 'save-too-large' });
    if (this.involves(owner)) return Promise.resolve({ ok: false, reason: 'session-busy' });
    if (this.#holder === null && !this.#busy && this.#queue.length === 0) {
      return Promise.resolve(this.#grant(owner, outputBoundBytes));
    }
    if (this.#queue.length >= this.#maxQueued)
      return Promise.resolve({ ok: false, reason: 'save-queue-full' });
    onQueued?.();
    return new Promise((resolve) => this.#queue.push({ owner, outputBoundBytes, resolve }));
  }

  /** Zeroes and frees the slot, then grants it to the next waiter. A second release is refused. */
  async release(grant: SaveGrant): Promise<LedgerResult<void>> {
    const holder = this.#holder;
    if (holder === null || holder.grant !== grant) return { ok: false, reason: 'stale-lease' };
    this.#holder = null;
    this.#busy = true;
    const released = await this.#ledger.release(holder.reservation);
    this.#busy = false;
    this.#next(!released.ok);
    return released;
  }

  /** Refuses every queued request of the owner, for example after its worker is lost. */
  cancelQueued(owner: number, reason: 'worker-lost' | 'closed'): number {
    let n = 0;
    for (let i = this.#queue.length - 1; i >= 0; i--) {
      if (this.#queue[i].owner === owner) {
        const [w] = this.#queue.splice(i, 1);
        w.resolve({ ok: false, reason });
        n++;
      }
    }
    return n;
  }

  /** Revokes write access of the held grant at once, before its asynchronous release. */
  revokeAccess(grant: SaveGrant): void {
    if (this.#holder?.grant === grant) this.#ledger.revoke(this.#holder.inner);
  }

  /** The grant that the owner holds, if any. */
  heldBy(owner: number): SaveGrant | null {
    return this.#holder?.owner === owner ? this.#holder.grant : null;
  }

  #grant(owner: number, outputBoundBytes: number): LedgerResult<SaveGrant> {
    const reservation = this.#ledger.reserve('save', owner);
    if (reservation === null) return { ok: false, reason: 'store-failed' };
    const inner = this.#ledger.access(reservation);
    if (inner === null) return { ok: false, reason: 'store-failed' };
    const grant: SaveGrant = Object.freeze({
      access: new BoundedAccess(inner, outputBoundBytes),
      outputBoundBytes,
    });
    this.#holder = { owner, reservation, grant, inner };
    return { ok: true, value: grant };
  }

  #next(failed: boolean): void {
    const w = this.#queue.shift();
    if (w === undefined) return;
    if (failed) {
      // A slot that could not be zeroed is never reused. Refuse every waiter.
      w.resolve({ ok: false, reason: 'store-failed' });
      for (const rest of this.#queue.splice(0)) rest.resolve({ ok: false, reason: 'store-failed' });
      return;
    }
    w.resolve(this.#grant(w.owner, w.outputBoundBytes));
  }
}

/** Limits writes to the declared output bound, so a save cannot use more than it reserved. */
class BoundedAccess implements RegionAccess {
  readonly #inner: RegionAccess;
  readonly capacity: number;

  constructor(inner: RegionAccess, bound: number) {
    this.#inner = inner;
    this.capacity = Math.min(bound, inner.capacity);
  }
  get kind() {
    return this.#inner.kind;
  }
  get size(): number {
    return this.#inner.size;
  }
  get revoked(): boolean {
    return this.#inner.revoked;
  }
  append(bytes: Uint8Array): Promise<LedgerResult<Extent>> {
    if (bytes instanceof Uint8Array && bytes.byteLength > this.capacity - this.#inner.size) {
      return Promise.resolve({ ok: false, reason: 'region-full' });
    }
    return this.#inner.append(bytes);
  }
  read(offset: number, length: number): Promise<LedgerResult<Uint8Array>> {
    return this.#inner.read(offset, length);
  }
  sync(): Promise<LedgerResult<void>> {
    return this.#inner.sync();
  }
}
