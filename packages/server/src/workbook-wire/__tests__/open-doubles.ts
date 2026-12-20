/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Doubles for the open replay stream tests: synthetic replay items, a recording sink and frame
// helpers. Synthetic bytes in memory only.
import type { ReplayItem } from '../../journal/types.ts';
import { encodeOpenStream } from '../open-encode.ts';
import { writeU53 } from '../open-frame.ts';
import type {
  OpenEncodeOutcome,
  OpenReplayCommand,
  OpenReplaySink,
  OpenStreamHead,
  OpenStreamLimits,
} from '../open-types.ts';

export const LIMITS: OpenStreamLimits = Object.freeze({
  maxStreamBytes: 1 << 16,
  maxBodyBytes: 4096,
  maxChunkBytes: 64,
  maxRecordBytes: 128,
});

/** Deterministic synthetic bytes. */
export function bytesOf(length: number, seed = 1): Uint8Array {
  const out = new Uint8Array(length);
  let x = seed * 2654435761;
  for (let i = 0; i < length; i++) {
    x = (x * 1103515245 + 12345) >>> 0;
    out[i] = x >>> 24;
  }
  return out;
}

export const generation = (seed = 7): Uint8Array => bytesOf(16, seed);

export function headOf(bodyBytes: number, over: Partial<OpenStreamHead> = {}): OpenStreamHead {
  return {
    generation: generation(),
    checkpointRevision: 4,
    checkpointEndSequence: 9,
    bodyBytes,
    bodyKind: 'xlsx',
    ...over,
  };
}

/** A compound body: `snapshotBytes u53 | snapshot | package`. */
export function compoundOf(snapshot: Uint8Array, pkg: Uint8Array): Uint8Array {
  const out = new Uint8Array(8 + snapshot.length + pkg.length);
  writeU53(new DataView(out.buffer), 0, snapshot.length);
  out.set(snapshot, 8);
  out.set(pkg, 8 + snapshot.length);
  return out;
}

/** Base items of `body` in pieces of `sizes` (the last size repeats). */
export function baseItems(
  body: Uint8Array,
  revision: number,
  sizes: readonly number[]
): ReplayItem[] {
  const out: ReplayItem[] = [];
  for (let at = 0, i = 0; at < body.length; i++) {
    const n = Math.min(sizes[Math.min(i, sizes.length - 1)], body.length - at);
    out.push({ kind: 'base', revision, bytes: body.subarray(at, at + n) });
    at += n;
  }
  return out;
}

export function commandItem(
  sequence: number,
  revision: number,
  requestId = sequence,
  text = `op-${sequence}`
): ReplayItem {
  return {
    kind: 'command',
    sequence,
    revision,
    requestId,
    payload: new TextEncoder().encode(text),
  };
}

/** A replay over `items`. `log` records each pull and whether the consumer closed it early. */
export function replayOf(items: Iterable<ReplayItem>, log: string[] = []) {
  const state = { pulled: 0, closed: false, finished: false };
  const iterable: AsyncIterable<ReplayItem> = {
    async *[Symbol.asyncIterator]() {
      try {
        for (const item of items) {
          state.pulled += 1;
          log.push(`pull:${item.kind}`);
          yield item;
        }
        state.finished = true;
      } finally {
        if (!state.finished) state.closed = true;
      }
    },
  };
  return { iterable, state };
}

/** Run the encoder to its end. */
export async function encodeAll(
  head: OpenStreamHead,
  replay: AsyncIterable<ReplayItem>,
  limits: OpenStreamLimits = LIMITS,
  signal?: AbortSignal
): Promise<{ frames: Uint8Array[]; outcome: OpenEncodeOutcome }> {
  const frames: Uint8Array[] = [];
  const gen = encodeOpenStream(head, replay, limits, signal);
  for (;;) {
    const step = await gen.next();
    if (step.done === true) return { frames, outcome: step.value };
    frames.push(step.value);
  }
}

export function concat(parts: readonly Uint8Array[]): Uint8Array {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let at = 0;
  for (const p of parts) {
    out.set(p, at);
    at += p.length;
  }
  return out;
}

/** A frame with any tag and body, for streams that the encoder would never write. */
export function rawFrame(tag: number, body: Uint8Array): Uint8Array {
  const out = new Uint8Array(5 + body.length);
  const view = new DataView(out.buffer);
  view.setUint8(0, tag);
  view.setUint32(1, body.length);
  out.set(body, 5);
  return out;
}

export interface SinkOptions {
  readonly refuseBase?: boolean;
  /** Run after the base was recorded. */
  readonly onBase?: () => void;
  /** Refuse (or throw at) the command with this sequence. */
  readonly refuseSequence?: number;
  readonly throwSequence?: number;
  /** Run after the command with this sequence was recorded. */
  readonly onCommand?: (cmd: OpenReplayCommand) => void;
}

/** A sink that records each call and copies what it gets. */
export function recordingSink(options: SinkOptions = {}, log: string[] = []) {
  const record = {
    base: [] as { head: OpenStreamHead; pkg: Uint8Array; snapshot: Uint8Array | null }[],
    commands: [] as { sequence: number; revision: number; requestId: number; text: string }[],
  };
  const sink: OpenReplaySink = {
    async base(head, pkg, snapshot) {
      log.push('sink:base');
      record.base.push({ head, pkg: pkg.slice(), snapshot: snapshot?.slice() ?? null });
      options.onBase?.();
      return options.refuseBase !== true;
    },
    async command(cmd) {
      log.push('sink:command');
      if (cmd.sequence === options.throwSequence) throw new Error('sink failure');
      record.commands.push({
        sequence: cmd.sequence,
        revision: cmd.revision,
        requestId: cmd.requestId,
        text: new TextDecoder().decode(cmd.payload),
      });
      options.onCommand?.(cmd);
      return cmd.sequence !== options.refuseSequence;
    },
  };
  return { sink, record };
}
