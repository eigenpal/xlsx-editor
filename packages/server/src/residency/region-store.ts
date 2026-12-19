/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Fixed-size storage regions (design section 6, "Storage"). One backing file of fixed length holds
// every region: one save slot, the active regions and the idle regions. The file is allocated before
// any session is admitted. A write is positional and stays inside its region. The store never
// appends, truncates or extends the file, so the total cannot grow past the global storage limit.
//
// The store checks region bounds itself, independently of the ledger that owns the regions. A defect
// in one layer cannot write outside a region. The parent adds a third layer when it launches the
// supervisor: a per-process file size limit equal to the layout total.
import { constants } from 'node:fs';
import { open, unlink, type FileHandle } from 'node:fs/promises';
import type { ResidencyProfile } from './limits.ts';

export type RegionKind = 'save' | 'active' | 'idle';

export interface Region {
  readonly kind: RegionKind;
  /** Index in the layout. */
  readonly index: number;
  /** Absolute byte offset in the backing store. */
  readonly start: number;
  readonly length: number;
}

export interface RegionLayout {
  readonly regions: readonly Region[];
  readonly totalBytes: number;
}

/** Save slot first, then active regions, then idle regions, end to end. */
export function layoutFor(profile: ResidencyProfile): RegionLayout {
  const regions: Region[] = [];
  let start = 0;
  const add = (kind: RegionKind, length: number) => {
    regions.push(Object.freeze({ kind, index: regions.length, start, length }));
    start += length;
  };
  add('save', profile.saveSlotBytes);
  for (let i = 0; i < profile.activeSessions; i++) add('active', profile.activeStorageBytes);
  for (let i = 0; i < profile.idleSessions; i++) add('idle', profile.idleStorageBytes);
  return Object.freeze({ regions: Object.freeze(regions), totalBytes: start });
}

/** Raw byte access to the regions. Offsets are relative to the region start. */
export interface RegionStore {
  readonly layout: RegionLayout;
  write(region: number, offset: number, bytes: Uint8Array): Promise<void>;
  /** Fills `into` completely from the region, or throws. */
  read(region: number, offset: number, into: Uint8Array): Promise<void>;
  /** Writes zeros over the first `length` bytes of the region. */
  zero(region: number, length: number): Promise<void>;
  /** Makes every completed write durable. */
  sync(): Promise<void>;
}

/** Throws when the range is not inside the region. The second bounds layer. */
export function checkRange(
  layout: RegionLayout,
  region: number,
  offset: number,
  length: number
): Region {
  const r = layout.regions[region];
  if (
    r === undefined ||
    !Number.isSafeInteger(offset) ||
    !Number.isSafeInteger(length) ||
    offset < 0 ||
    length < 0 ||
    offset > r.length ||
    length > r.length - offset
  ) {
    throw new RangeError('range outside region');
  }
  return r;
}

export interface FileStoreCheck {
  readonly sizeBytes: number;
  readonly allocatedBytes: number;
  readonly sizeUnchanged: boolean;
  readonly allocationUnchanged: boolean;
}

/**
 * A region store over one preallocated file. The trusted parent supplies the path. It is never
 * derived from an identity. The file is created exclusively with owner-only mode and without
 * following a symbolic link. Zeros are written over the whole length, then the allocated blocks are
 * checked, so a sparse or compressed file is refused before any session is admitted.
 *
 * Limitation: a copy-on-write file system can need new blocks for an overwrite. The parent must
 * refuse such a file system or prove the behavior; this class cannot detect it.
 */
export class FileRegionStore implements RegionStore {
  readonly layout: RegionLayout;
  readonly #handle: FileHandle;
  readonly #path: string;
  readonly #zeros: Uint8Array;
  readonly #allocated: number;
  #closed = false;

  private constructor(
    path: string,
    handle: FileHandle,
    layout: RegionLayout,
    chunk: number,
    allocated: number
  ) {
    this.#path = path;
    this.#handle = handle;
    this.layout = layout;
    this.#zeros = new Uint8Array(chunk);
    this.#allocated = allocated;
  }

  static async create(
    path: string,
    layout: RegionLayout,
    chunkBytes: number
  ): Promise<FileRegionStore> {
    if (!Number.isSafeInteger(chunkBytes) || chunkBytes <= 0 || layout.totalBytes <= 0) {
      throw new RangeError('invalid store size');
    }
    const flags = constants.O_RDWR | constants.O_CREAT | constants.O_EXCL | constants.O_NOFOLLOW;
    const handle = await open(path, flags, 0o600);
    try {
      const zeros = new Uint8Array(chunkBytes);
      for (let at = 0; at < layout.totalBytes;) {
        const n = Math.min(chunkBytes, layout.totalBytes - at);
        at += await writeFully(handle, zeros, n, at);
      }
      await handle.datasync();
      const st = await handle.stat();
      const allocated = st.blocks * 512;
      if (st.size !== layout.totalBytes || allocated < layout.totalBytes) {
        throw new Error('preallocation not verified');
      }
      return new FileRegionStore(path, handle, layout, chunkBytes, allocated);
    } catch (error) {
      await handle.close();
      await unlink(path);
      throw error;
    }
  }

  async write(region: number, offset: number, bytes: Uint8Array): Promise<void> {
    this.#open();
    const r = checkRange(this.layout, region, offset, bytes.byteLength);
    await writeFully(this.#handle, bytes, bytes.byteLength, r.start + offset);
  }

  async read(region: number, offset: number, into: Uint8Array): Promise<void> {
    this.#open();
    const r = checkRange(this.layout, region, offset, into.byteLength);
    for (let done = 0; done < into.byteLength;) {
      const { bytesRead } = await this.#handle.read(
        into,
        done,
        into.byteLength - done,
        r.start + offset + done
      );
      if (bytesRead <= 0) throw new Error('short read');
      done += bytesRead;
    }
  }

  async zero(region: number, length: number): Promise<void> {
    this.#open();
    const r = checkRange(this.layout, region, 0, length);
    for (let at = 0; at < length;) {
      const n = Math.min(this.#zeros.byteLength, length - at);
      at += await writeFully(this.#handle, this.#zeros, n, r.start + at);
    }
  }

  async sync(): Promise<void> {
    this.#open();
    await this.#handle.datasync();
  }

  /** Confirms that the file kept its length and its allocated blocks. */
  async check(): Promise<FileStoreCheck> {
    this.#open();
    const st = await this.#handle.stat();
    const allocatedBytes = st.blocks * 512;
    return {
      sizeBytes: st.size,
      allocatedBytes,
      sizeUnchanged: st.size === this.layout.totalBytes,
      allocationUnchanged: allocatedBytes === this.#allocated,
    };
  }

  /** Closes the file and removes it. Idempotent. */
  async dispose(): Promise<void> {
    if (this.#closed) return;
    this.#closed = true;
    await this.#handle.close();
    await unlink(this.#path);
  }

  #open(): void {
    if (this.#closed) throw new Error('store closed');
  }
}

async function writeFully(
  handle: FileHandle,
  bytes: Uint8Array,
  length: number,
  position: number
): Promise<number> {
  for (let done = 0; done < length;) {
    const { bytesWritten } = await handle.write(bytes, done, length - done, position + done);
    if (bytesWritten <= 0) throw new Error('short write');
    done += bytesWritten;
  }
  return length;
}
