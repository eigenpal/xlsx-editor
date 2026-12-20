/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The bounded receipt window (design section 2, "Durable edits", retry). It keeps the most recent
// request ids with their content digest and revision. When it is full, it drops the smallest id
// and raises the watermark to it. Every id in the window is above the watermark, so an id at or
// below the watermark that is not in the window is expired, never new.
import {
  DIGEST_BYTES,
  RECEIPT_BYTES,
  SNAPSHOT_FIXED_BYTES,
  readU64,
  sameBytes,
  writeU64,
} from './frame.ts';
import { isCount, isPositiveId, type ReceiptLookup } from './types.ts';

interface Receipt {
  readonly revision: number;
  readonly digest: Uint8Array;
}

export class ReceiptWindow {
  readonly limit: number;
  #entries = new Map<number, Receipt>();
  #watermark = 0;

  constructor(limit: number) {
    this.limit = limit;
  }

  get size(): number {
    return this.#entries.size;
  }

  get watermark(): number {
    return this.#watermark;
  }

  lookup(requestId: number, digest: Uint8Array): ReceiptLookup {
    const r = this.#entries.get(requestId);
    if (r !== undefined) {
      return sameBytes(r.digest, digest)
        ? { kind: 'duplicate', revision: r.revision }
        : { kind: 'conflict' };
    }
    return requestId <= this.#watermark ? { kind: 'expired' } : { kind: 'new' };
  }

  /**
   * The caller checked that the lookup is `new`. The digest is copied: `Uint8Array.from` makes new
   * bytes, where `slice` of a `Buffer` would keep a view of memory that the caller can change.
   */
  record(requestId: number, revision: number, digest: Uint8Array): void {
    this.#entries.set(requestId, { revision, digest: Uint8Array.from(digest) });
    if (this.#entries.size <= this.limit) return;
    let min = requestId;
    for (const id of this.#entries.keys()) if (id < min) min = id;
    this.#entries.delete(min);
    this.#watermark = Math.max(this.#watermark, min);
  }

  /** The receipts part of a `checkpoint-end` payload: watermark u64, count u32, entries. */
  encodedBytes(): number {
    return SNAPSHOT_FIXED_BYTES + RECEIPT_BYTES * this.#entries.size;
  }

  encode(into: Uint8Array, at: number): void {
    const view = new DataView(into.buffer, into.byteOffset);
    writeU64(view, at, this.#watermark);
    view.setUint32(at + 8, this.#entries.size, true);
    let p = at + 12;
    for (const id of [...this.#entries.keys()].sort((a, b) => a - b)) {
      const r = this.#entries.get(id) as Receipt;
      writeU64(view, p, id);
      writeU64(view, p + 8, r.revision);
      into.set(r.digest, p + 16);
      p += RECEIPT_BYTES;
    }
  }

  /**
   * Replaces the window with a snapshot. Refuses a snapshot that the window cannot have written:
   * too many entries, ids not ascending, an id at or below the watermark, or a wrong length.
   */
  load(bytes: Uint8Array, at: number, maxRevision: number): boolean {
    if (at + 12 > bytes.byteLength) return false;
    const view = new DataView(bytes.buffer, bytes.byteOffset);
    const watermark = readU64(view, at);
    const count = view.getUint32(at + 8, true);
    if (!isCount(watermark) || count > this.limit) return false;
    if (at + 12 + count * RECEIPT_BYTES !== bytes.byteLength) return false;
    const next = new Map<number, Receipt>();
    let prev = watermark;
    for (let i = 0, p = at + 12; i < count; i++, p += RECEIPT_BYTES) {
      const id = readU64(view, p);
      const revision = readU64(view, p + 8);
      if (!isPositiveId(id) || id <= prev || !isPositiveId(revision) || revision > maxRevision) {
        return false;
      }
      next.set(id, {
        revision,
        digest: Uint8Array.from(bytes.subarray(p + 16, p + 16 + DIGEST_BYTES)),
      });
      prev = id;
    }
    this.#entries = next;
    this.#watermark = watermark;
    return true;
  }
}
