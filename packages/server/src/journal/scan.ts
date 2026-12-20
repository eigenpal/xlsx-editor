/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The reopen scan. It reads every frame from offset 0 and rebuilds the journal state: revision,
// sequence, writer token, receipts, the base checkpoint and the pending checkpoint. It verifies the
// SHA-256 of every checkpoint body. A writer rewinds after every failed write, so only the last
// frame can be incomplete. An invalid frame at the tail is torn and the caller rewinds it. An
// invalid frame that has durable frames after it is corruption, and the scan refuses.
import { createHash } from 'node:crypto';
import {
  BEGIN_PAYLOAD_BYTES,
  COMMAND_PREFIX_BYTES,
  crc32,
  DIGEST_BYTES,
  decodeHeader,
  END_FIXED_BYTES,
  type FrameHeader,
  type FrameKind,
  GENERATION_BYTES,
  HEADER_BYTES,
  maxFrameBytes,
  OPEN_PAYLOAD_BYTES,
  PROMOTE_PAYLOAD_BYTES,
  RECEIPT_BYTES,
  readU64At,
  sameBytes,
} from './frame.ts';
import { ReceiptWindow } from './receipts.ts';
import type { JournalRegion } from './region.ts';
import { isCount, type JournalLimits } from './types.ts';

/** Where one complete checkpoint is. */
export interface CheckpointRef {
  readonly revision: number;
  readonly beginSequence: number;
  readonly endSequence: number;
  readonly beginOffset: number;
  readonly bodyOffset: number;
  readonly bodyBytes: number;
  /** The first byte after its `checkpoint-end` frame. */
  readonly endOffset: number;
}

export interface ScanState {
  generation: Uint8Array;
  /** The first byte after the `open` frame. */
  openEnd: number;
  revision: number;
  sequence: number;
  writerToken: number;
  receipts: ReceiptWindow;
  base: CheckpointRef | null;
  pending: CheckpointRef | null;
  /** `upload`: the base is the first checkpoint. `promoted`: a promotion made it the base. */
  baseOrigin: 'upload' | 'promoted';
  /** Command frames after the base, and after the pending checkpoint. */
  commandsSinceBase: number;
  commandsSincePending: number;
  /** Command payload bytes (the record, without the journal prefix) after the base and pending. */
  payloadBytesSinceBase: number;
  payloadBytesSincePending: number;
  /** The end of the last valid frame. */
  size: number;
}

export type ScanResult =
  | { readonly ok: true; readonly state: ScanState; readonly tornAt: number | null }
  | { readonly ok: false; readonly reason: 'read' | 'corrupt' | 'digest' };

export type FrameRead =
  | {
      readonly kind: 'frame';
      readonly header: FrameHeader;
      readonly payload: Uint8Array;
      readonly end: number;
    }
  /** Not a valid frame. `length` is known when the header is valid. */
  | { readonly kind: 'bad'; readonly length: number | null }
  /** A valid header with a payload over the limits: never a torn write. */
  | { readonly kind: 'oversize' }
  | { readonly kind: 'read' };

/**
 * A copy in a new `Uint8Array`. `Buffer#slice` and a region read can give a view of shared memory,
 * and a view held in journal state would change with that memory.
 */
export function copyBytes(bytes: Uint8Array): Uint8Array {
  const out = new Uint8Array(bytes.byteLength);
  out.set(bytes);
  return out;
}

/**
 * The largest payload that a writer with these limits writes in a frame of this kind. The bound of
 * the largest kind is not enough: a command over `maxPayloadBytes` can be smaller than a full
 * `checkpoint-end`, and a reopen with these limits must never take it.
 */
function maxPayloadFor(kind: FrameKind, limits: JournalLimits): number {
  switch (kind) {
    case 'command':
      return COMMAND_PREFIX_BYTES + limits.maxPayloadBytes;
    case 'checkpoint-end':
      return END_FIXED_BYTES + RECEIPT_BYTES * limits.receiptLimit;
    case 'open':
      return OPEN_PAYLOAD_BYTES;
    case 'checkpoint-begin':
      return BEGIN_PAYLOAD_BYTES;
    case 'promote':
      return PROMOTE_PAYLOAD_BYTES;
    case 'fence':
      return 0;
  }
}

/** Reads and checks one frame that must end at or before `limit`. */
export async function readFrame(
  region: JournalRegion,
  at: number,
  limit: number,
  limits: JournalLimits
): Promise<FrameRead> {
  if (limit - at < HEADER_BYTES) return { kind: 'bad', length: null };
  const head = await region.read(at, HEADER_BYTES);
  if (head === null || head.byteLength !== HEADER_BYTES) return { kind: 'read' };
  const header = decodeHeader(head);
  if (header === null) return { kind: 'bad', length: null };
  if (header.payloadBytes > maxPayloadFor(header.kind, limits)) return { kind: 'oversize' };
  const end = at + HEADER_BYTES + header.payloadBytes;
  if (end > limit) return { kind: 'bad', length: end - at };
  let payload: Uint8Array = new Uint8Array(0);
  if (header.payloadBytes > 0) {
    const p = await region.read(at + HEADER_BYTES, header.payloadBytes);
    if (p === null || p.byteLength !== header.payloadBytes) return { kind: 'read' };
    // The scan keeps parts of the payload (generation, receipt digests): never a shared view.
    payload = copyBytes(p);
  }
  if (crc32(payload) !== header.payloadCrc) return { kind: 'bad', length: end - at };
  return { kind: 'frame', header, payload, end };
}

/**
 * True when a valid frame header starts anywhere in (`at`, `size`). Reads at most `size - at`
 * bytes, in overlapping pieces of at most `chunkBytes`.
 */
async function headerAfter(
  region: JournalRegion,
  at: number,
  size: number,
  chunkBytes: number
): Promise<boolean | 'read'> {
  for (let start = at + 1; size - start >= HEADER_BYTES;) {
    const n = Math.min(chunkBytes, size - start);
    const bytes = await region.read(start, n);
    if (bytes === null || bytes.byteLength !== n) return 'read';
    for (let i = 0; i + HEADER_BYTES <= n; i++) {
      if (decodeHeader(bytes.subarray(i, i + HEADER_BYTES)) !== null) return true;
    }
    start += n - HEADER_BYTES + 1;
  }
  return false;
}

/** The SHA-256 of `length` bytes at `offset`, read in chunks. `null` on a read failure. */
export async function digestRange(
  region: JournalRegion,
  offset: number,
  length: number,
  chunkBytes: number
): Promise<Uint8Array | null> {
  const hash = createHash('sha256');
  for (let at = offset; at < offset + length;) {
    const n = Math.min(chunkBytes, offset + length - at);
    const piece = await region.read(at, n);
    if (piece === null || piece.byteLength !== n) return null;
    hash.update(piece);
    at += n;
  }
  return new Uint8Array(hash.digest());
}

const CORRUPT = { ok: false, reason: 'corrupt' } as const;
const READ = { ok: false, reason: 'read' } as const;

export async function scanJournal(
  region: JournalRegion,
  limits: JournalLimits
): Promise<ScanResult> {
  const size = region.size;
  const maxFrame = maxFrameBytes(limits);
  /**
   * A bad frame at `at` is a torn tail only when no durable frame can follow it. With a valid
   * header, the frame must reach the end. Without one, the bytes after it must hold no frame header.
   */
  const tail = async (
    at: number,
    length: number | null,
    tornAt: number,
    s: ScanState
  ): Promise<ScanResult> => {
    const torn: ScanResult = { ok: true, state: s, tornAt };
    if (length !== null) return at + length >= size ? torn : CORRUPT;
    if (size - at > maxFrame) return CORRUPT;
    const later = await headerAfter(region, at, size, limits.chunkBytes);
    if (later === 'read') return READ;
    return later ? CORRUPT : torn;
  };

  const first = await readFrame(region, 0, size, limits);
  if (first.kind === 'read') return READ;
  if (first.kind === 'oversize') return CORRUPT;
  if (first.kind === 'bad') return await tail(0, first.length, 0, emptyState());
  const s = openState(first.header, first.payload, first.end, limits);
  if (s === null) return CORRUPT;

  let at = first.end;
  while (at < size) {
    const f = await readFrame(region, at, size, limits);
    if (f.kind === 'read') return READ;
    if (f.kind === 'oversize') return CORRUPT;
    if (f.kind === 'bad') return await tail(at, f.length, at, s);
    const h = f.header;
    if (h.sequence <= s.sequence) return CORRUPT;
    // The writer token never goes back, and a fence raises it. A compacted copy drops the fence
    // frames before its base, so another frame can carry a higher token than the frame before it.
    if (h.kind === 'fence' ? h.writerToken <= s.writerToken : h.writerToken < s.writerToken) {
      return CORRUPT;
    }
    if (h.kind === 'checkpoint-begin') {
      const token = s.writerToken;
      s.writerToken = h.writerToken;
      const r = await scanCheckpoint(region, limits, s, at, f.header, f.payload, size);
      if (r.kind === 'torn') {
        s.writerToken = token;
        return await tail(r.badAt, r.length, at, s);
      }
      if (r.kind !== 'ok') return r.kind === 'read' ? READ : { ok: false, reason: r.kind };
      at = r.ref.endOffset;
      continue;
    }
    if (!applyFrame(s, h, f.payload)) return CORRUPT;
    s.sequence = h.sequence;
    s.writerToken = h.writerToken;
    s.size = f.end;
    at = f.end;
  }
  return { ok: true, state: s, tornAt: null };
}

/** The state of a region whose first frame is torn: no open frame, no base. */
function emptyState(): ScanState {
  return {
    generation: new Uint8Array(GENERATION_BYTES),
    openEnd: 0,
    revision: 0,
    sequence: 0,
    writerToken: 0,
    receipts: new ReceiptWindow(1),
    base: null,
    pending: null,
    baseOrigin: 'upload',
    commandsSinceBase: 0,
    commandsSincePending: 0,
    payloadBytesSinceBase: 0,
    payloadBytesSincePending: 0,
    size: 0,
  };
}

function openState(
  h: FrameHeader,
  payload: Uint8Array,
  end: number,
  limits: JournalLimits
): ScanState | null {
  if (h.kind !== 'open' || h.revision !== 1 || payload.byteLength !== OPEN_PAYLOAD_BYTES)
    return null;
  // The imported cache generation is 0 for a new open.
  if (readU64At(payload, GENERATION_BYTES) !== 0) return null;
  return {
    generation: copyBytes(payload.subarray(0, GENERATION_BYTES)),
    openEnd: end,
    revision: 1,
    sequence: h.sequence,
    writerToken: h.writerToken,
    receipts: new ReceiptWindow(limits.receiptLimit),
    base: null,
    pending: null,
    baseOrigin: 'upload',
    commandsSinceBase: 0,
    commandsSincePending: 0,
    payloadBytesSinceBase: 0,
    payloadBytesSincePending: 0,
    size: end,
  };
}

/** Applies a `command`, `fence` or `promote` frame. False means the frame is corrupt. */
function applyFrame(s: ScanState, h: FrameHeader, payload: Uint8Array): boolean {
  switch (h.kind) {
    case 'command': {
      if (payload.byteLength < COMMAND_PREFIX_BYTES || s.base === null) return false;
      if (h.revision !== s.revision && h.revision !== s.revision + 1) return false;
      const requestId = readU64At(payload, 0);
      const digest = payload.subarray(8, 8 + DIGEST_BYTES);
      if (requestId <= 0 || s.receipts.lookup(requestId, digest).kind !== 'new') return false;
      s.receipts.record(requestId, h.revision, digest);
      s.revision = h.revision;
      s.commandsSinceBase++;
      s.commandsSincePending++;
      s.payloadBytesSinceBase += payload.byteLength - COMMAND_PREFIX_BYTES;
      s.payloadBytesSincePending += payload.byteLength - COMMAND_PREFIX_BYTES;
      return true;
    }
    case 'fence':
      return payload.byteLength === 0 && h.revision === s.revision;
    case 'promote': {
      if (payload.byteLength !== PROMOTE_PAYLOAD_BYTES || h.revision !== s.revision) return false;
      const target = readU64At(payload, 0);
      // A compacted copy starts at the base, so the frame that promoted the base can name it.
      if (s.pending === null) {
        if (s.base === null || target !== s.base.beginSequence) return false;
        s.baseOrigin = 'promoted';
        return true;
      }
      if (target !== s.pending.beginSequence) return false;
      s.base = s.pending;
      s.pending = null;
      s.baseOrigin = 'promoted';
      s.commandsSinceBase = s.commandsSincePending;
      s.commandsSincePending = 0;
      s.payloadBytesSinceBase = s.payloadBytesSincePending;
      s.payloadBytesSincePending = 0;
      return true;
    }
    default:
      return false;
  }
}

type CheckpointScan =
  | { readonly kind: 'ok'; readonly ref: CheckpointRef }
  | { readonly kind: 'torn'; readonly badAt: number; readonly length: number | null }
  | { readonly kind: 'read' | 'corrupt' | 'digest' };

async function scanCheckpoint(
  region: JournalRegion,
  limits: JournalLimits,
  s: ScanState,
  at: number,
  h: FrameHeader,
  payload: Uint8Array,
  size: number
): Promise<CheckpointScan> {
  const declared = readU64At(payload, 0);
  // A checkpoint is of the current revision. The first one of a compacted copy is the base, which
  // follows the `open` frame directly, so it can be of a later revision.
  const revisionOk = s.base === null ? h.revision >= s.revision : h.revision === s.revision;
  if (payload.byteLength !== BEGIN_PAYLOAD_BYTES || !isCount(declared) || !revisionOk) {
    return { kind: 'corrupt' };
  }
  const bodyOffset = at + HEADER_BYTES + BEGIN_PAYLOAD_BYTES;
  const bodyEnd = bodyOffset + declared;
  // The body runs past the written bytes: the checkpoint is the torn tail.
  if (bodyEnd > size) return { kind: 'torn', badAt: at, length: size - at };
  const end = await readFrame(region, bodyEnd, size, limits);
  if (end.kind === 'read') return { kind: 'read' };
  if (end.kind === 'oversize') return { kind: 'corrupt' };
  if (end.kind === 'bad') return { kind: 'torn', badAt: bodyEnd, length: end.length };
  const e = end.header;
  const p = end.payload;
  if (e.kind !== 'checkpoint-end' || e.sequence <= h.sequence || e.revision !== h.revision) {
    return { kind: 'corrupt' };
  }
  if (e.writerToken !== s.writerToken || p.byteLength < END_FIXED_BYTES) return { kind: 'corrupt' };
  if (readU64At(p, DIGEST_BYTES) !== declared || readU64At(p, DIGEST_BYTES + 8) !== h.sequence) {
    return { kind: 'corrupt' };
  }
  const digest = await digestRange(region, bodyOffset, declared, limits.chunkBytes);
  if (digest === null) return { kind: 'read' };
  if (!sameBytes(digest, p.subarray(0, DIGEST_BYTES))) return { kind: 'digest' };
  if (!s.receipts.load(p, DIGEST_BYTES + 16, h.revision)) return { kind: 'corrupt' };
  const ref: CheckpointRef = {
    revision: h.revision,
    beginSequence: h.sequence,
    endSequence: e.sequence,
    beginOffset: at,
    bodyOffset,
    bodyBytes: declared,
    endOffset: end.end,
  };
  if (s.base === null) s.base = ref;
  else s.pending = ref;
  if (s.pending === null) {
    s.commandsSinceBase = 0;
    s.payloadBytesSinceBase = 0;
  }
  s.commandsSincePending = 0;
  s.payloadBytesSincePending = 0;
  s.revision = h.revision;
  s.sequence = e.sequence;
  s.size = end.end;
  return { kind: 'ok', ref };
}
