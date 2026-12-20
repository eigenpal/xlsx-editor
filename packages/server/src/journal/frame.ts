/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Journal frames. Every frame is one header and one payload, written by one append. A checkpoint
// body is raw bytes between a `checkpoint-begin` and a `checkpoint-end` frame, so the core package
// bytes stay contiguous and are never copied into frames. All integers are little-endian.
//
//   0 magic u32 | 4 version u8 | 5 kind u8 | 6 zero u16 | 8 sequence u64 | 16 revision u64 |
//  24 writer token u64 | 32 payload bytes u32 | 36 payload CRC-32 u32 | 40 zero u32 |
//  44 header CRC-32 u32 (over bytes 0 to 43)
import { isCount, isPositiveId, type JournalLimits } from './types.ts';

export const HEADER_BYTES = 48;
export const DIGEST_BYTES = 32;
export const GENERATION_BYTES = 16;
/** The command payload prefix: request id u64 and the content digest. */
export const COMMAND_PREFIX_BYTES = 8 + DIGEST_BYTES;
export const OPEN_PAYLOAD_BYTES = GENERATION_BYTES + 8;
export const BEGIN_PAYLOAD_BYTES = 8;
export const PROMOTE_PAYLOAD_BYTES = 8;
/** The `checkpoint-end` payload before its receipts: digest, body bytes, begin sequence, watermark, count. */
export const SNAPSHOT_FIXED_BYTES = 8 + 4;
export const END_FIXED_BYTES = DIGEST_BYTES + 8 + 8 + SNAPSHOT_FIXED_BYTES;
export const RECEIPT_BYTES = 8 + 8 + DIGEST_BYTES;
export const MAX_RECEIPTS = 1024;

const MAGIC = 0x4e524a58;
const VERSION = 1;
const TWO32 = 2 ** 32;

export type FrameKind =
  'open' | 'checkpoint-begin' | 'checkpoint-end' | 'command' | 'fence' | 'promote';

const KIND_CODES: readonly FrameKind[] = [
  'open',
  'checkpoint-begin',
  'checkpoint-end',
  'command',
  'fence',
  'promote',
];

export interface FrameHeader {
  readonly kind: FrameKind;
  readonly sequence: number;
  readonly revision: number;
  readonly writerToken: number;
  readonly payloadBytes: number;
  readonly payloadCrc: number;
}

const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c >>> 0;
  }
  return t;
})();

/** CRC-32 (reflected, polynomial 0xEDB88320), as in the ZIP container. */
export function crc32(bytes: Uint8Array): number {
  let c = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) c = CRC_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

export function writeU64(view: DataView, at: number, n: number): void {
  view.setUint32(at, n % TWO32, true);
  view.setUint32(at + 4, Math.floor(n / TWO32), true);
}

/** A u64 that is not a safe integer reads as -1, which every caller refuses. */
export function readU64(view: DataView, at: number): number {
  const lo = view.getUint32(at, true);
  const hi = view.getUint32(at + 4, true);
  return hi >= 2 ** 21 ? -1 : hi * TWO32 + lo;
}

/** The largest frame for these limits: a maximal command or a maximal `checkpoint-end`. */
export function maxFrameBytes(limits: JournalLimits): number {
  return (
    HEADER_BYTES +
    Math.max(
      COMMAND_PREFIX_BYTES + limits.maxPayloadBytes,
      END_FIXED_BYTES + RECEIPT_BYTES * limits.receiptLimit
    )
  );
}

export function encodeFrame(
  kind: FrameKind,
  sequence: number,
  revision: number,
  writerToken: number,
  payload: Uint8Array
): Uint8Array {
  const out = new Uint8Array(HEADER_BYTES + payload.byteLength);
  const view = new DataView(out.buffer);
  view.setUint32(0, MAGIC, true);
  out[4] = VERSION;
  out[5] = KIND_CODES.indexOf(kind) + 1;
  writeU64(view, 8, sequence);
  writeU64(view, 16, revision);
  writeU64(view, 24, writerToken);
  view.setUint32(32, payload.byteLength, true);
  view.setUint32(36, crc32(payload), true);
  view.setUint32(44, crc32(out.subarray(0, 44)), true);
  out.set(payload, HEADER_BYTES);
  return out;
}

/**
 * Checks the header bytes only. `null` means the bytes are not a frame header. The caller checks
 * the payload length against its limits: a valid header with a long payload is not a torn write.
 */
export function decodeHeader(bytes: Uint8Array): FrameHeader | null {
  if (bytes.byteLength < HEADER_BYTES) return null;
  const view = new DataView(bytes.buffer, bytes.byteOffset, HEADER_BYTES);
  if (view.getUint32(0, true) !== MAGIC || bytes[4] !== VERSION) return null;
  if (view.getUint16(6, true) !== 0 || view.getUint32(40, true) !== 0) return null;
  if (view.getUint32(44, true) !== crc32(bytes.subarray(0, 44))) return null;
  const kind = KIND_CODES[bytes[5] - 1];
  const sequence = readU64(view, 8);
  const revision = readU64(view, 16);
  const writerToken = readU64(view, 24);
  const payloadBytes = view.getUint32(32, true);
  if (kind === undefined || !isPositiveId(sequence) || !isPositiveId(revision)) return null;
  if (!isPositiveId(writerToken) || !isCount(payloadBytes)) return null;
  return {
    kind,
    sequence,
    revision,
    writerToken,
    payloadBytes,
    payloadCrc: view.getUint32(36, true),
  };
}

export function u64Payload(n: number): Uint8Array {
  const out = new Uint8Array(8);
  writeU64(new DataView(out.buffer), 0, n);
  return out;
}

export function readU64At(bytes: Uint8Array, at: number): number {
  if (at + 8 > bytes.byteLength) return -1;
  return readU64(new DataView(bytes.buffer, bytes.byteOffset + at, 8), 0);
}

export function commandPayload(
  requestId: number,
  digest: Uint8Array,
  payload: Uint8Array
): Uint8Array {
  const out = new Uint8Array(COMMAND_PREFIX_BYTES + payload.byteLength);
  writeU64(new DataView(out.buffer), 0, requestId);
  out.set(digest, 8);
  out.set(payload, COMMAND_PREFIX_BYTES);
  return out;
}

export function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.byteLength !== b.byteLength) return false;
  for (let i = 0; i < a.byteLength; i++) if (a[i] !== b[i]) return false;
  return true;
}
