/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Types and limits of the open replay stream (server-workbook-calculation, design section 5). The
 * supervisor encodes it from the durable journal replay, and the worker decodes it one frame at a
 * time. Every field is a number, a fixed byte array or a fixed code: no free text.
 */
import {
  OPEN_COMMAND_FIXED_BYTES,
  OPEN_FRAME_HEADER_BYTES,
  OPEN_GENERATION_BYTES,
  OPEN_MAX_FRAME_BODY,
  OPEN_MAX_RECEIPT_WINDOW,
  isU53,
} from './open-frame.ts';

/** `xlsx`: the body is the package bytes. `compound`: `snapshotBytes u53 | snapshot | package`. */
export type OpenBodyKind = 'xlsx' | 'compound';

/** The `begin` frame: what the stream restores. */
export interface OpenStreamHead {
  /** The 16-byte session generation of the journal. */
  readonly generation: Uint8Array;
  /** The logical revision of the checkpoint. Commands replay on top of it. */
  readonly checkpointRevision: number;
  /** The journal sequence of the checkpoint end frame. Every command sequence is above it. */
  readonly checkpointEndSequence: number;
  /** Bytes of the checkpoint body, compound prefix and snapshot included. */
  readonly bodyBytes: number;
  readonly bodyKind: OpenBodyKind;
  /**
   * The receipts that the durable journal keeps (`JournalLimits.receiptLimit`), from 1 to
   * `OPEN_MAX_RECEIPT_WINDOW`. The worker keeps the same window, so a request id expires at the
   * same point in the worker and in the journal. Absent: the stream states none (the field is 0),
   * and a writer refuses to open it.
   */
  readonly receiptWindow?: number;
}

/** Limits that the encoder and the decoder check. Both sides use the same values. */
export interface OpenStreamLimits {
  /** The whole stream, every frame header included. It must fit the job channel. */
  readonly maxStreamBytes: number;
  /** The checkpoint body. */
  readonly maxBodyBytes: number;
  /** One `base` frame body. The encoder splits longer replay pieces. */
  readonly maxChunkBytes: number;
  /** One command record payload. */
  readonly maxRecordBytes: number;
}

/**
 * Why a stream stopped. `limits`: the limits themselves are invalid. `malformed`: a frame or a
 * field does not parse, or bytes follow the end. `truncated`: the input ended before a verified
 * end. `too-large`: a frame, the body or the stream passes its limit. `order`: a frame arrived in
 * the wrong place or a sequence did not increase. `revision`: a revision step is not 0 or 1, or
 * the final revision differs from the expected one. `digest`: the body digest differs.
 * `identity`: the end frame does not match the stream. `cancelled`: the signal aborted.
 * `source-failed`: the journal replay failed. `sink-refused`: a callback refused or threw.
 */
export type OpenStreamRefusal =
  | 'limits'
  | 'malformed'
  | 'truncated'
  | 'too-large'
  | 'order'
  | 'revision'
  | 'digest'
  | 'identity'
  | 'cancelled'
  | 'source-failed'
  | 'sink-refused';

/** The counts of a complete stream. The encoder and the decoder report the same values. */
export interface OpenStreamTotals {
  /** Frames before the end frame, begin included. */
  readonly frames: number;
  readonly commands: number;
  /** The sequence of the last command, or the checkpoint end sequence without commands. */
  readonly lastSequence: number;
  /** The revision after the last command, or the checkpoint revision without commands. */
  readonly finalRevision: number;
}

export type OpenEncodeOutcome =
  | ({ readonly ok: true; readonly bytes: number } & OpenStreamTotals)
  | { readonly ok: false; readonly reason: OpenStreamRefusal };

export type OpenDecodeResult =
  | ({ readonly ok: true; readonly head: OpenStreamHead } & OpenStreamTotals)
  | { readonly ok: false; readonly reason: OpenStreamRefusal };

/** One replayed command record, as the journal stored it. */
export interface OpenReplayCommand {
  readonly sequence: number;
  readonly revision: number;
  readonly requestId: number;
  /** The record payload. Owned: the decoder keeps no reference to it. */
  readonly payload: Uint8Array;
}

/** The worker callbacks. The decoder calls them in stream order, one at a time. */
export interface OpenReplaySink {
  /**
   * Once, after the body digest matched. `pkg` and `snapshot` are owned: the decoder keeps no
   * reference to them. `snapshot` is `null` for an `xlsx` body. Resolve `false` to refuse.
   */
  base(head: OpenStreamHead, pkg: Uint8Array, snapshot: Uint8Array | null): Promise<boolean>;
  /** Once per command, in sequence order. Resolve `false` to refuse. */
  command(cmd: OpenReplayCommand): Promise<boolean>;
}

/** Decoder limits: the stream limits, and optionally the final revision from `context.revision`. */
export interface OpenDecodeLimits extends OpenStreamLimits {
  readonly expectedRevision?: number;
}

/**
 * `true` once `signal` aborted. A call, not a property read: the signal can abort during any
 * await, so each check must read it again and never use a narrowed earlier value.
 */
export const isAborted = (signal: AbortSignal | undefined): boolean => signal?.aborted === true;

const positive = (n: unknown): n is number => isU53(n) && n > 0;

/** `true` when every limit is a positive safe integer and each frame fits a u32 body length. */
export function validLimits(l: OpenStreamLimits): boolean {
  return (
    l !== null &&
    typeof l === 'object' &&
    positive(l.maxStreamBytes) &&
    positive(l.maxBodyBytes) &&
    positive(l.maxChunkBytes) &&
    isU53(l.maxRecordBytes) &&
    l.maxChunkBytes <= OPEN_MAX_FRAME_BODY &&
    OPEN_COMMAND_FIXED_BYTES + l.maxRecordBytes <= OPEN_MAX_FRAME_BODY &&
    l.maxStreamBytes >= OPEN_FRAME_HEADER_BYTES
  );
}

/** `true` for a head whose fields have their types and ranges. Limits are checked apart. */
export function validHead(h: OpenStreamHead): boolean {
  return (
    h !== null &&
    typeof h === 'object' &&
    h.generation instanceof Uint8Array &&
    h.generation.length === OPEN_GENERATION_BYTES &&
    isU53(h.checkpointRevision) &&
    isU53(h.checkpointEndSequence) &&
    positive(h.bodyBytes) &&
    (h.bodyKind === 'xlsx' || h.bodyKind === 'compound') &&
    (h.receiptWindow === undefined || validReceiptWindow(h.receiptWindow))
  );
}

/** `true` for a receipt window that a `begin` frame can state: 1 to `OPEN_MAX_RECEIPT_WINDOW`. */
export function validReceiptWindow(n: unknown): n is number {
  return positive(n) && n <= OPEN_MAX_RECEIPT_WINDOW;
}
