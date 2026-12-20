/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Supervisor side of the open replay stream (server-workbook-calculation, design section 5). It
 * turns one `journal.replay()` into frames. Memory: one frame at a time; it keeps no part of the
 * journal. State: the generator owns a SHA-256 of the body and a few counters, and drops them
 * when it ends. On any failure it stops at once without an `end` frame, so a partial stream can
 * never decode as complete. When the caller stops early, the `for await` closes the replay.
 * Cancellation is checked before `begin` and right after each yield that is not the last, so an
 * aborted stream pulls no further replay item and emits no further frame.
 */
import { createHash } from 'node:crypto';
import type { ReplayItem } from '../journal/types.ts';
import {
  OPEN_BASE_END_BYTES,
  OPEN_BEGIN_BYTES,
  OPEN_RECEIPT_WINDOW_AT,
  OPEN_COMMAND_FIXED_BYTES,
  OPEN_END_BYTES,
  OPEN_FRAME_HEADER_BYTES,
  OPEN_TAGS,
  isU53,
  frameOf,
  writeU53,
} from './open-frame.ts';
import {
  type OpenEncodeOutcome,
  type OpenStreamHead,
  type OpenStreamLimits,
  type OpenStreamRefusal,
  isAborted,
  validHead,
  validLimits,
} from './open-types.ts';

const refuse = (reason: OpenStreamRefusal): OpenEncodeOutcome => ({ ok: false, reason });

/** The `begin` frame of `head`. */
export function beginFrame(head: OpenStreamHead): Uint8Array {
  return frameOf(OPEN_TAGS.begin, OPEN_BEGIN_BYTES, (body, view) => {
    body.set(head.generation, 0);
    writeU53(view, 16, head.checkpointRevision);
    writeU53(view, 24, head.checkpointEndSequence);
    writeU53(view, 32, head.bodyBytes);
    view.setUint8(40, head.bodyKind === 'xlsx' ? 1 : 2);
    // The receipt window, or 0 for none. `validHead` bounds it. Bytes 43 to 48 stay zero.
    view.setUint16(OPEN_RECEIPT_WINDOW_AT, head.receiptWindow ?? 0);
  });
}

/**
 * The frames of one replay. Each yielded frame is a new buffer that the caller owns. The return
 * value is the outcome: the totals of a complete stream, or the first refusal.
 */
export async function* encodeOpenStream(
  head: OpenStreamHead,
  replay: AsyncIterable<ReplayItem>,
  limits: OpenStreamLimits,
  signal?: AbortSignal
): AsyncGenerator<Uint8Array, OpenEncodeOutcome> {
  if (!validLimits(limits)) return refuse('limits');
  if (!validHead(head)) return refuse('malformed');
  if (head.bodyBytes > limits.maxBodyBytes) return refuse('too-large');
  // An owned plain copy: `slice` on a `Buffer` would return a view of the caller's bytes.
  const generation = new Uint8Array(head.generation);
  let bytes = 0;
  let frames = 0;
  /** Count a frame against the stream limit. `false`: it does not fit. */
  const fits = (frame: Uint8Array): boolean => {
    if (bytes + frame.length > limits.maxStreamBytes) return false;
    bytes += frame.length;
    frames += 1;
    return true;
  };

  const begin = beginFrame({ ...head, generation });
  if (!fits(begin)) return refuse('too-large');
  if (isAborted(signal)) return refuse('cancelled');
  yield begin;
  if (isAborted(signal)) return refuse('cancelled');

  const hash = createHash('sha256');
  let filled = 0;
  let inBase = true;
  let commands = 0;
  let lastSequence = head.checkpointEndSequence;
  let revision = head.checkpointRevision;

  /** The `base-end` frame, once the whole body went out. */
  const baseEnd = (): Uint8Array | OpenStreamRefusal => {
    if (filled !== head.bodyBytes) return 'truncated';
    inBase = false;
    const digest = hash.digest();
    const frame = frameOf(OPEN_TAGS.baseEnd, OPEN_BASE_END_BYTES, (body) => body.set(digest));
    return fits(frame) ? frame : 'too-large';
  };

  for await (const item of replay) {
    if (isAborted(signal)) return refuse('cancelled');
    if (item.kind === 'failed') return refuse('source-failed');
    if (item.kind === 'base') {
      if (!inBase) return refuse('order');
      if (item.revision !== head.checkpointRevision) return refuse('revision');
      const piece = item.bytes;
      if (!(piece instanceof Uint8Array) || piece.length === 0) return refuse('malformed');
      if (filled + piece.length > head.bodyBytes) return refuse('malformed');
      // A longer journal piece is split: no frame body passes the chunk limit.
      for (let at = 0; at < piece.length; at += limits.maxChunkBytes) {
        const part = piece.subarray(at, Math.min(piece.length, at + limits.maxChunkBytes));
        const frame = frameOf(OPEN_TAGS.base, part.length, (body) => body.set(part));
        if (!fits(frame)) return refuse('too-large');
        hash.update(part);
        filled += part.length;
        yield frame;
        if (isAborted(signal)) return refuse('cancelled');
      }
      continue;
    }
    // A command.
    if (inBase) {
      const end = baseEnd();
      if (typeof end === 'string') return refuse(end);
      yield end;
      if (isAborted(signal)) return refuse('cancelled');
    }
    const { sequence, requestId, payload } = item;
    if (!isU53(sequence) || !isU53(item.revision) || !isU53(requestId) || requestId === 0)
      return refuse('malformed');
    if (!(payload instanceof Uint8Array)) return refuse('malformed');
    if (sequence <= lastSequence) return refuse('order');
    if (item.revision !== revision && item.revision !== revision + 1) return refuse('revision');
    if (payload.length > limits.maxRecordBytes) return refuse('too-large');
    const frame = frameOf(OPEN_TAGS.command, OPEN_COMMAND_FIXED_BYTES + payload.length, (b, v) => {
      writeU53(v, 0, sequence);
      writeU53(v, 8, item.revision);
      writeU53(v, 16, requestId);
      b.set(payload, OPEN_COMMAND_FIXED_BYTES);
    });
    if (!fits(frame)) return refuse('too-large');
    lastSequence = sequence;
    revision = item.revision;
    commands += 1;
    yield frame;
    if (isAborted(signal)) return refuse('cancelled');
  }
  if (isAborted(signal)) return refuse('cancelled');
  if (inBase) {
    const end = baseEnd();
    if (typeof end === 'string') return refuse(end);
    yield end;
    if (isAborted(signal)) return refuse('cancelled');
  }
  const totals = { frames, commands, lastSequence, finalRevision: revision };
  const end = frameOf(OPEN_TAGS.end, OPEN_END_BYTES, (body, view) => {
    body.set(generation, 0);
    writeU53(view, 16, totals.frames);
    writeU53(view, 24, totals.commands);
    writeU53(view, 32, totals.lastSequence);
    writeU53(view, 40, totals.finalRevision);
  });
  if (bytes + end.length > limits.maxStreamBytes) return refuse('too-large');
  bytes += end.length;
  yield end;
  return { ok: true, bytes, ...totals };
}

/** Bytes of a stream with no commands and `bodyBytes` in `chunks` base frames. */
export function openStreamBytes(bodyBytes: number, chunks: number): number {
  return (
    OPEN_FRAME_HEADER_BYTES * (3 + chunks) +
    OPEN_BEGIN_BYTES +
    bodyBytes +
    OPEN_BASE_END_BYTES +
    OPEN_END_BYTES
  );
}
