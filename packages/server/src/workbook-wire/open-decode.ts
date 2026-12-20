/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Worker side of the open replay stream (server-workbook-calculation, design section 5). It takes
 * the stream in any split, checks one frame at a time and calls the sink in order.
 *
 * Memory: the checkpoint body (at most `maxBodyBytes`, allocated at `begin` after the check) and
 * one partial frame body (at most `maxRecordBytes` plus the command prefix). A `base` frame is
 * copied straight into the body. Nothing grows with the number of commands.
 *
 * State and disposal: the decoder owns the body until the sink gets it, then drops it. The first
 * refusal is final: the decoder drops every buffer, and no callback runs after it. The writer must
 * publish nothing until the result is `ok`.
 */
import { createHash } from 'node:crypto';
import {
  OPEN_BASE_END_BYTES,
  OPEN_BEGIN_BYTES,
  OPEN_RECEIPT_WINDOW_AT,
  OPEN_RESERVED_AT,
  OPEN_COMMAND_FIXED_BYTES,
  OPEN_COMPOUND_PREFIX_BYTES,
  OPEN_END_BYTES,
  OPEN_FRAME_HEADER_BYTES,
  OPEN_GENERATION_BYTES,
  OPEN_TAGS,
  isU53,
  readU53,
  sameBytes,
  viewOf,
} from './open-frame.ts';
import {
  type OpenDecodeLimits,
  type OpenDecodeResult,
  type OpenReplaySink,
  type OpenStreamHead,
  type OpenStreamRefusal,
  isAborted,
  validLimits,
  validReceiptWindow,
} from './open-types.ts';

/** Incremental decoder of one replay stream. */
export interface OpenStreamDecoder {
  /**
   * Feed the next bytes, in any split. Resolves after the callbacks of every complete frame ran:
   * `null` while the stream wants more input, else the final result. Calls never overlap: a
   * second call waits for the first.
   */
  push(bytes: Uint8Array): Promise<OpenDecodeResult | null>;
  /** The input ended. Without a verified `end` frame the result is `truncated`. */
  finish(): Promise<OpenDecodeResult>;
}

type Phase = 'begin' | 'base' | 'commands' | 'done';

/** Create a decoder. The sink is called one frame at a time, in stream order. */
export function createOpenDecoder(
  limits: OpenDecodeLimits,
  sink: OpenReplaySink,
  signal?: AbortSignal
): OpenStreamDecoder {
  const valid =
    validLimits(limits) &&
    (limits.expectedRevision === undefined || isU53(limits.expectedRevision));
  let result: OpenDecodeResult | null = valid ? null : { ok: false, reason: 'limits' };
  let phase: Phase = 'begin';
  let streamBytes = 0;
  // The frame being read: its header, then its body.
  const header = new Uint8Array(OPEN_FRAME_HEADER_BYTES);
  let headerFill = 0;
  let tag = 0;
  let need = 0;
  let frame: Uint8Array | null = null;
  let frameFill = 0;
  // Stream state.
  let head: OpenStreamHead | null = null;
  let body: Uint8Array | null = null;
  let bodyFill = 0;
  let frames = 0;
  let commands = 0;
  let lastSequence = 0;
  let revision = 0;
  let queue: Promise<unknown> = Promise.resolve();

  const stop = (reason: OpenStreamRefusal): OpenDecodeResult => {
    result = { ok: false, reason };
    body = null;
    frame = null;
    head = null;
    return result;
  };

  /** The largest body that a frame of `t` may state, or -1 for an unknown tag. */
  const maxBody = (t: number): number => {
    switch (t) {
      case OPEN_TAGS.begin:
        return OPEN_BEGIN_BYTES;
      case OPEN_TAGS.base:
        return limits.maxChunkBytes;
      case OPEN_TAGS.baseEnd:
        return OPEN_BASE_END_BYTES;
      case OPEN_TAGS.command:
        return OPEN_COMMAND_FIXED_BYTES + limits.maxRecordBytes;
      case OPEN_TAGS.end:
        return OPEN_END_BYTES;
      default:
        return -1;
    }
  };

  /** Check a frame header before any byte of its body is kept. */
  const startFrame = (): OpenStreamRefusal | null => {
    const view = viewOf(header);
    tag = view.getUint8(0);
    need = view.getUint32(1);
    const max = maxBody(tag);
    if (max < 0) return 'malformed';
    if (need > max) return 'too-large';
    const fixed =
      tag === OPEN_TAGS.begin || tag === OPEN_TAGS.baseEnd || tag === OPEN_TAGS.end
        ? max
        : tag === OPEN_TAGS.command
          ? -1
          : 0;
    if (fixed > 0 && need !== fixed) return 'malformed';
    if (tag === OPEN_TAGS.command && need < OPEN_COMMAND_FIXED_BYTES) return 'malformed';
    if (tag === OPEN_TAGS.base) {
      if (phase !== 'base' || body === null || head === null) return 'order';
      if (need === 0) return 'malformed';
      if (bodyFill + need > head.bodyBytes) return 'malformed';
      return null; // Base bytes go straight into the body.
    }
    frame = new Uint8Array(need);
    frameFill = 0;
    return null;
  };

  /** Act on one complete frame. */
  const endFrame = async (): Promise<OpenStreamRefusal | null> => {
    const f = frame;
    frame = null;
    switch (tag) {
      case OPEN_TAGS.begin: {
        if (phase !== 'begin' || f === null) return 'order';
        const v = viewOf(f);
        const checkpointRevision = readU53(v, 16);
        const checkpointEndSequence = readU53(v, 24);
        const bodyBytes = readU53(v, 32);
        const kind = v.getUint8(40);
        if (checkpointRevision === null || checkpointEndSequence === null || bodyBytes === null)
          return 'malformed';
        if (kind !== 1 && kind !== 2) return 'malformed';
        const receiptWindow = v.getUint16(OPEN_RECEIPT_WINDOW_AT);
        if (receiptWindow !== 0 && !validReceiptWindow(receiptWindow)) return 'malformed';
        for (let i = OPEN_RESERVED_AT; i < OPEN_BEGIN_BYTES; i++)
          if (f[i] !== 0) return 'malformed';
        if (bodyBytes === 0) return 'malformed';
        if (kind === 2 && bodyBytes < OPEN_COMPOUND_PREFIX_BYTES) return 'malformed';
        if (bodyBytes > limits.maxBodyBytes) return 'too-large';
        head = Object.freeze({
          generation: f.slice(0, OPEN_GENERATION_BYTES),
          checkpointRevision,
          checkpointEndSequence,
          bodyBytes,
          bodyKind: kind === 1 ? 'xlsx' : 'compound',
          ...(receiptWindow === 0 ? {} : { receiptWindow }),
        });
        body = new Uint8Array(bodyBytes);
        bodyFill = 0;
        lastSequence = checkpointEndSequence;
        revision = checkpointRevision;
        phase = 'base';
        return null;
      }
      case OPEN_TAGS.base:
        return null; // Copied while reading.
      case OPEN_TAGS.baseEnd: {
        if (phase !== 'base' || f === null || body === null || head === null) return 'order';
        if (bodyFill !== head.bodyBytes) return 'truncated';
        const digest = createHash('sha256').update(body).digest();
        if (!sameBytes(digest, f)) return 'digest';
        let pkg: Uint8Array = body;
        let snapshot: Uint8Array | null = null;
        if (head.bodyKind === 'compound') {
          if (body.length < OPEN_COMPOUND_PREFIX_BYTES) return 'malformed';
          const size = readU53(viewOf(body), 0);
          if (size === null || OPEN_COMPOUND_PREFIX_BYTES + size > body.length) return 'malformed';
          snapshot = body.subarray(OPEN_COMPOUND_PREFIX_BYTES, OPEN_COMPOUND_PREFIX_BYTES + size);
          pkg = body.subarray(OPEN_COMPOUND_PREFIX_BYTES + size);
        }
        // The sink owns the body from here: the decoder drops its reference first.
        body = null;
        phase = 'commands';
        return (await call(() => sink.base(head as OpenStreamHead, pkg, snapshot)))
          ? null
          : 'sink-refused';
      }
      case OPEN_TAGS.command: {
        if (phase !== 'commands' || f === null) return 'order';
        const v = viewOf(f);
        const sequence = readU53(v, 0);
        const rev = readU53(v, 8);
        const requestId = readU53(v, 16);
        if (sequence === null || rev === null || requestId === null || requestId === 0)
          return 'malformed';
        if (sequence <= lastSequence) return 'order';
        if (rev !== revision && rev !== revision + 1) return 'revision';
        lastSequence = sequence;
        revision = rev;
        commands += 1;
        const payload = f.subarray(OPEN_COMMAND_FIXED_BYTES);
        return (await call(() => sink.command({ sequence, revision: rev, requestId, payload })))
          ? null
          : 'sink-refused';
      }
      case OPEN_TAGS.end: {
        if (phase !== 'commands' || f === null || head === null) return 'order';
        const v = viewOf(f);
        const endFrames = readU53(v, 16);
        const endCommands = readU53(v, 24);
        const endSequence = readU53(v, 32);
        const finalRevision = readU53(v, 40);
        if (
          endFrames === null ||
          endCommands === null ||
          endSequence === null ||
          finalRevision === null
        )
          return 'malformed';
        if (
          !sameBytes(f.subarray(0, OPEN_GENERATION_BYTES), head.generation) ||
          endFrames !== frames ||
          endCommands !== commands ||
          endSequence !== lastSequence ||
          finalRevision !== revision
        )
          return 'identity';
        if (limits.expectedRevision !== undefined && finalRevision !== limits.expectedRevision)
          return 'revision';
        phase = 'done';
        result = Object.freeze({
          ok: true,
          head,
          frames,
          commands,
          lastSequence,
          finalRevision,
        });
        return null;
      }
      default:
        return 'malformed';
    }
  };

  /** A sink call: `false` or a throw is a refusal. */
  const call = async (fn: () => Promise<boolean>): Promise<boolean> => {
    try {
      return (await fn()) === true;
    } catch {
      return false;
    }
  };

  const consume = async (bytes: Uint8Array): Promise<OpenDecodeResult | null> => {
    if (result !== null) {
      if (result.ok && bytes.length > 0) return stop('malformed');
      return result;
    }
    if (!(bytes instanceof Uint8Array)) return stop('malformed');
    if (isAborted(signal)) return stop('cancelled');
    if (streamBytes + bytes.length > limits.maxStreamBytes) return stop('too-large');
    streamBytes += bytes.length;
    let at = 0;
    while (at < bytes.length) {
      if (phase === 'done') return stop('malformed');
      if (headerFill < OPEN_FRAME_HEADER_BYTES) {
        const take = Math.min(OPEN_FRAME_HEADER_BYTES - headerFill, bytes.length - at);
        header.set(bytes.subarray(at, at + take), headerFill);
        headerFill += take;
        at += take;
        if (headerFill < OPEN_FRAME_HEADER_BYTES) break;
        const bad = startFrame();
        if (bad !== null) return stop(bad);
        if (need > 0) continue;
      } else {
        const take = Math.min(need - (tag === OPEN_TAGS.base ? 0 : frameFill), bytes.length - at);
        const piece = bytes.subarray(at, at + take);
        at += take;
        if (tag === OPEN_TAGS.base) {
          (body as Uint8Array).set(piece, bodyFill);
          bodyFill += take;
          need -= take;
          if (need > 0) continue;
        } else {
          (frame as Uint8Array).set(piece, frameFill);
          frameFill += take;
          if (frameFill < need) continue;
        }
      }
      // One frame is complete.
      headerFill = 0;
      frames += tag === OPEN_TAGS.end ? 0 : 1;
      const bad = await endFrame();
      if (bad !== null) return stop(bad);
      if (isAborted(signal)) return stop('cancelled');
    }
    return result;
  };

  return {
    push(bytes) {
      const next = queue.then(() => consume(bytes));
      queue = next.catch(() => undefined);
      return next;
    },
    finish() {
      const next = queue.then((): OpenDecodeResult => {
        if (result !== null) return result;
        return stop(isAborted(signal) ? 'cancelled' : 'truncated');
      });
      queue = next.catch(() => undefined);
      return next;
    },
  };
}

/** Decode one whole stream held in one buffer, with the same checks as the incremental decoder. */
export async function decodeOpenStream(
  bytes: Uint8Array,
  limits: OpenDecodeLimits,
  sink: OpenReplaySink,
  signal?: AbortSignal
): Promise<OpenDecodeResult> {
  const decoder = createOpenDecoder(limits, sink, signal);
  const pushed = await decoder.push(bytes);
  return pushed ?? decoder.finish();
}
