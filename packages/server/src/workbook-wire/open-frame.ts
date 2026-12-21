/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The frame codec of the open replay stream (server-workbook-calculation, design section 5:
 * "Keep a bounded durable checkpoint and ordered edit journal. Replay typed operations without
 * calculation after process loss"). ECMA-376 is silent on transport between server processes;
 * the checkpoint body that travels here is an ECMA-376 Part 2 package or a project compound body,
 * and this layer never reads its content.
 *
 * Every integer is big endian. A u53 is 8 bytes read with `DataView` as two 32-bit words; a high
 * word above 21 bits is refused, so every value fits `Number.MAX_SAFE_INTEGER` exactly and is never
 * truncated. A frame is `tag u8 | bodyLength u32 | body`.
 */

/** Bytes of a frame header: the tag and the body length. */
export const OPEN_FRAME_HEADER_BYTES = 5;
export const OPEN_GENERATION_BYTES = 16;
export const OPEN_DIGEST_BYTES = 32;
/** The u53 snapshot length that starts a compound body. */
export const OPEN_COMPOUND_PREFIX_BYTES = 8;

export const OPEN_TAGS = Object.freeze({
  begin: 1,
  base: 2,
  baseEnd: 3,
  command: 4,
  end: 5,
} as const);
export type OpenTag = (typeof OPEN_TAGS)[keyof typeof OPEN_TAGS];

/**
 * `generation[16] | checkpointRevision | checkpointEndSequence | bodyBytes | bodyKind u8 |
 * receiptWindow u16 | 0[6]`. The receipt window (bytes 41 and 42) is the number of receipts that
 * the durable journal keeps; 0 states none. The last six bytes stay reserved and must be zero.
 */
export const OPEN_BEGIN_BYTES = OPEN_GENERATION_BYTES + 3 * 8 + 1 + 8;
/** The offset of the receipt window in the `begin` body, and of the first reserved byte after it. */
export const OPEN_RECEIPT_WINDOW_AT = 41;
export const OPEN_RESERVED_AT = 43;
/**
 * The largest receipt window that a `begin` frame states: the receipt bound of a journal
 * (`MAX_RECEIPTS` of `journal/frame.ts`, which a test keeps equal).
 */
export const OPEN_MAX_RECEIPT_WINDOW = 1024;
/** The SHA-256 of the whole checkpoint body. */
export const OPEN_BASE_END_BYTES = OPEN_DIGEST_BYTES;
/** `sequence | revision | requestId`, then the record payload. */
export const OPEN_COMMAND_FIXED_BYTES = 3 * 8;
/** `generation[16] | frames | commands | lastSequence | finalRevision` */
export const OPEN_END_BYTES = OPEN_GENERATION_BYTES + 4 * 8;

/** The largest body length that a u32 header field can state. */
export const OPEN_MAX_FRAME_BODY = 0xffff_ffff;

const HIGH_LIMIT = 0x20_0000; // 2^21: a high word at or above it does not fit 53 bits.
const WORD = 0x1_0000_0000; // 2^32

/** `true` for a safe integer that is at least zero. */
export const isU53 = (n: unknown): n is number =>
  typeof n === 'number' && Number.isSafeInteger(n) && n >= 0;

/** Write `n` at `at` as a big-endian u53. The caller has checked `isU53(n)`. */
export function writeU53(view: DataView, at: number, n: number): void {
  const high = Math.floor(n / WORD);
  view.setUint32(at, high);
  view.setUint32(at + 4, n - high * WORD);
}

/** Read a big-endian u53, or `null` when the value needs more than 53 bits. */
export function readU53(view: DataView, at: number): number | null {
  const high = view.getUint32(at);
  if (high >= HIGH_LIMIT) return null;
  return high * WORD + view.getUint32(at + 4);
}

/** A view over exactly the bytes of `bytes`, whatever its offset in its buffer. */
export const viewOf = (bytes: Uint8Array): DataView =>
  new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

/** A new frame of `tag` with a body of `bodyBytes`, filled by `fill`. */
export function frameOf(
  tag: OpenTag,
  bodyBytes: number,
  fill: (body: Uint8Array, view: DataView) => void
): Uint8Array {
  const out = new Uint8Array(OPEN_FRAME_HEADER_BYTES + bodyBytes);
  const view = viewOf(out);
  view.setUint8(0, tag);
  view.setUint32(1, bodyBytes);
  const body = out.subarray(OPEN_FRAME_HEADER_BYTES);
  fill(body, viewOf(body));
  return out;
}

/** Constant-structure comparison of two byte arrays. */
export function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a[i] ^ b[i];
  return diff === 0;
}
