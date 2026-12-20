/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The supervisor side of workbook open and bounded reads (server task 2.2; design section 2,
 * item 1: "Stream the file once into bounded storage. Open it inside an isolated process with
 * existing read limits"). The supervisor never parses the workbook.
 *
 * - `stageInput` streams the host's input once into the session's empty active region, in writes
 *   of at most the residency I/O size. It counts the real bytes (never the declared size), hashes
 *   them, refuses more than the bound or the declaration, and syncs. The stored bytes are the
 *   durable checkpoint of revision 1 as they are: nothing reserializes them.
 * - `openStored` reads that extent back in chunks and streams it to the worker after a frame
 *   header with the revision, the length and the SHA-256 that residency verified. It hashes what
 *   it reads back and fails the stream on a mismatch; the worker checks the same digest.
 * - `decodeHeldView` checks the held reply of a read against its typed query.
 */
import { createHash } from 'node:crypto';
import type { CheckpointOutcome, CheckpointRecord } from '../residency/hooks';
import type { RegionAccess } from '../residency/storage-ledger';
import type { TransportClock } from '../transport/clock';
import { collectBody } from '../transport/incoming';
import {
  OPEN_FRAME_BYTES,
  OPEN_REVISION,
  OPEN_SUMMARY_BYTES,
  type OpenReply,
  type ViewPage,
  type ViewQuery,
  type WorkbookInput,
  decodeOpenSummary,
  encodeOpenFrame,
} from '../workbook/protocol';
import { decodeViewPage } from '../workbook/view-page';
import { type MaintenanceDeps, maintenanceExhausted } from './maintenance';
import type { ReplyMetadata } from './metadata';

export type InputRefusal =
  | 'input-too-large'
  | 'input-incomplete'
  | 'input-storage'
  | 'input-quarantined'
  | 'closed'
  | 'aborted';

export type DurableRecord = Extract<CheckpointOutcome, { kind: 'durable' }>;

export interface StageBounds {
  readonly maxBytes: number;
  readonly chunkBytes: number;
  /** The one deadline and abort of the whole upload, through the sync and the adoption. */
  readonly deadline: UploadDeadline;
}

const TIMEOUT = Symbol('timeout');
const CLOSED = Symbol('closed');
type Ended = typeof TIMEOUT | typeof CLOSED;

/** The value of `UploadDeadline.run` when the step lost against the deadline or the abort. */
export const ENDED = Symbol('ended');

// The `aborted` getter of every signal, from its prototype: a replaced property cannot hide it.
const SIGNAL_ABORTED = Object.getOwnPropertyDescriptor(AbortSignal.prototype, 'aborted')?.get as (
  this: AbortSignal
) => boolean;

/**
 * One deadline and one abort for an upload, so a stalled source or a stalled write cannot hold
 * the slot. `run` races one step against both. Each step has its own promise: no reaction stays
 * on a shared promise, so the number of chunks does not grow memory.
 *
 * The timer only wakes a waiting step. The deadline itself is the absolute time `due`, checked
 * against the clock before a step starts, when it resolves, and at each `refusal` read (before
 * the adoption and the launch). So a clock that passed `due` while its timer callback is still
 * queued, or an abort just after `run`, never lets a step count.
 */
export class UploadDeadline {
  #ended: Ended | null = null;
  #wake: ((ended: Ended) => void) | null = null;
  readonly #clock: TransportClock;
  readonly #due: number;
  readonly #signal: AbortSignal;
  readonly #cancel: () => void;
  readonly #unlisten: () => void;

  constructor(clock: TransportClock, deadlineMs: number, signal: AbortSignal) {
    this.#clock = clock;
    this.#due = clock.now() + deadlineMs;
    this.#signal = signal;
    this.#cancel = clock.schedule(deadlineMs, () => this.#end(TIMEOUT));
    const onAbort = (): void => this.#end(CLOSED);
    signal.addEventListener('abort', onAbort, { once: true });
    this.#unlisten = () => signal.removeEventListener('abort', onAbort);
    this.#check();
  }

  /** The refusal once the deadline passed or the upload was aborted, else null. */
  get refusal(): InputRefusal | null {
    this.#check();
    if (this.#ended === null) return null;
    return this.#ended === CLOSED ? 'closed' : 'input-incomplete';
  }

  /** Runs one step. Gives `ENDED` when the deadline or the abort comes first. */
  run<T>(work: () => PromiseLike<T> | T): Promise<T | typeof ENDED> {
    this.#check();
    if (this.#ended !== null) return Promise.resolve(ENDED);
    return new Promise<T | typeof ENDED>((resolve, reject) => {
      const wake = (): void => resolve(ENDED);
      this.#wake = wake;
      const clear = (): void => {
        if (this.#wake === wake) this.#wake = null;
      };
      Promise.resolve()
        .then(() => {
          // The step starts later than `run`: an abort or a deadline in between stops it here.
          this.#check();
          return this.#ended === null ? work() : ENDED;
        })
        .then(
          (value) => {
            clear();
            this.#check();
            resolve(this.#ended === null ? value : ENDED);
          },
          (error: unknown) => {
            clear();
            reject(error);
          }
        );
    });
  }

  dispose(): void {
    this.#cancel();
    this.#unlisten();
  }

  #check(): void {
    if (this.#ended !== null) return;
    if (Reflect.apply(SIGNAL_ABORTED, this.#signal, []) === true) this.#end(CLOSED);
    else if (this.#clock.now() >= this.#due) this.#end(TIMEOUT);
  }

  #end(ended: Ended): void {
    if (this.#ended !== null) return;
    this.#ended = ended;
    const wake = this.#wake;
    this.#wake = null;
    wake?.(ended);
  }
}

/**
 * The host input, read once. Each field of the caller's object is read one time, inside a guard,
 * so a getter that throws or a later swap of the source changes nothing.
 */
export interface InputDescriptor {
  readonly declaredBytes: number;
  readonly chunks: object;
  readonly iterate: (this: unknown) => unknown;
}

export function describeInput(input: unknown): InputDescriptor | undefined {
  try {
    if (input === null || typeof input !== 'object') return undefined;
    const declaredBytes: unknown = (input as WorkbookInput).declaredBytes;
    const chunks: unknown = (input as WorkbookInput).chunks;
    if (!Number.isSafeInteger(declaredBytes) || (declaredBytes as number) < 1) return undefined;
    if (chunks === null || typeof chunks !== 'object') return undefined;
    const iterate: unknown = (chunks as AsyncIterable<unknown>)[Symbol.asyncIterator];
    if (typeof iterate !== 'function') return undefined;
    return Object.freeze({
      declaredBytes: declaredBytes as number,
      chunks,
      iterate: iterate as InputDescriptor['iterate'],
    });
  } catch {
    return undefined;
  }
}

/**
 * Makes the iterator now and reads its `next` method once. A source that refuses (for example a
 * locked stream) gives undefined. An iterator without a usable `next` is released, never pulled.
 * The result calls only the method read here, so a getter cannot change it later.
 */
export function openSource(input: InputDescriptor): AsyncIterator<unknown> | undefined {
  let made: unknown;
  try {
    made = Reflect.apply(input.iterate, input.chunks, []);
  } catch {
    return undefined;
  }
  if (made === null || typeof made !== 'object') return undefined;
  const raw = made as AsyncIterator<unknown>;
  let next: unknown;
  try {
    next = raw.next;
  } catch {
    next = undefined;
  }
  if (typeof next !== 'function') {
    closeSource(raw);
    return undefined;
  }
  const pull = next as AsyncIterator<unknown>['next'];
  return {
    next: () => Reflect.apply(pull, raw, []) as Promise<IteratorResult<unknown>>,
    return: async () => {
      const end: unknown = raw.return;
      if (typeof end === 'function') await Reflect.apply(end, raw, []);
      return { done: true, value: undefined };
    },
  };
}

/** Releases a source without waiting. Never throws. */
export function closeSource(iterator: AsyncIterator<unknown>): void {
  void Promise.resolve()
    .then(() => iterator.return?.())
    .catch(() => undefined);
}

// The length getter of every typed array, from its prototype: a subclass cannot replace it.
const TYPED_LENGTH = Object.getOwnPropertyDescriptor(
  Object.getPrototypeOf(Uint8Array.prototype) as object,
  'length'
)?.get as (this: Uint8Array) => number;

/** A private copy of a chunk through its internal slots, or undefined for any other value. */
export function copyChunk(value: unknown, room: number): Uint8Array | 'too-large' | undefined {
  if (!(value instanceof Uint8Array)) return undefined;
  const length = Reflect.apply(TYPED_LENGTH, value, []) as number;
  if (length > room) return 'too-large';
  // `set` from a typed array reads its bytes, never a getter, a species or a shared view. A
  // Buffer slice would alias the caller's memory between the hash and the write.
  const copy = new Uint8Array(length);
  copy.set(value);
  return copy;
}

/** The most empty chunks in a row that a source may yield before the upload fails. */
export const MAX_EMPTY_CHUNKS = 8;

/** Streams the input into the empty region. Returns its durable record, revision 1. */
export async function stageInput(
  storage: RegionAccess,
  input: InputDescriptor,
  iterator: AsyncIterator<unknown>,
  bounds: StageBounds
): Promise<{ ok: true; record: DurableRecord } | { ok: false; reason: InputRefusal }> {
  const stop = (reason: InputRefusal) => {
    closeSource(iterator);
    return { ok: false as const, reason };
  };
  const declared = input.declaredBytes;
  const limit = Math.min(declared, bounds.maxBytes);
  const deadline = bounds.deadline;
  if (deadline.refusal !== null) return stop(deadline.refusal);
  if (storage.revoked || storage.size !== 0 || limit > storage.capacity)
    return stop('input-storage');
  // Every step (pull, write, sync) races the deadline and the abort. Once either fires, no
  // further write or pull starts, and a late write or sync cannot make the open succeed. The
  // ledger pins the region until a write that lost the race ends.
  const hash = createHash('sha256');
  let total = 0;
  let first = -1;
  let empty = 0;
  try {
    for (;;) {
      const step = await deadline.run(() => iterator.next());
      if (step === ENDED) return stop(deadline.refusal ?? 'input-incomplete');
      if (step === null || typeof step !== 'object') return stop('input-incomplete');
      if ((step as IteratorResult<unknown>).done === true) break;
      const chunk = copyChunk((step as IteratorResult<unknown>).value, limit - total);
      if (chunk === 'too-large') return stop('input-too-large');
      if (chunk === undefined) return stop('input-incomplete');
      // A source that yields only empty chunks makes no progress: bound the run of them.
      if (chunk.length === 0) {
        if (++empty > MAX_EMPTY_CHUNKS) return stop('input-incomplete');
        continue;
      }
      empty = 0;
      for (let at = 0; at < chunk.length; at += bounds.chunkBytes) {
        const slice = chunk.subarray(at, Math.min(chunk.length, at + bounds.chunkBytes));
        hash.update(slice);
        const appended = await deadline.run(() => storage.append(slice));
        if (appended === ENDED) return stop(deadline.refusal ?? 'input-incomplete');
        if (!appended.ok) return stop('input-storage');
        if (first < 0) first = appended.value.offset;
        total += slice.length;
      }
    }
    if (total !== declared || first !== 0) return { ok: false, reason: 'input-incomplete' };
    const synced = await deadline.run(() => storage.sync());
    if (synced === ENDED) return { ok: false, reason: deadline.refusal ?? 'input-incomplete' };
    if (!synced.ok) return { ok: false, reason: 'input-storage' };
  } catch {
    return stop('input-incomplete');
  }
  return {
    ok: true,
    record: {
      kind: 'durable',
      revision: OPEN_REVISION,
      replayBoundary: OPEN_REVISION,
      extent: { offset: 0, length: total },
      sha256: hash.digest('hex'),
    },
  };
}

/**
 * Opens the stored extent in the worker. Returns its summary, `over-budget` for a load that
 * completed or refused at its CPU or time limit, or null on any
 * other fault.
 */
export async function openStored(
  deps: MaintenanceDeps,
  storage: RegionAccess,
  record: CheckpointRecord
): Promise<OpenReply | 'over-budget' | null> {
  const { offset, length } = record.extent;
  if (!/^[0-9a-f]{64}$/.test(record.sha256)) return null;
  const frame = encodeOpenFrame({
    revision: record.revision,
    length,
    sha256: Uint8Array.from(Buffer.from(record.sha256, 'hex')),
  });
  if (frame === undefined) return null;
  const chunk = deps.ioChunkBytes;
  async function* chunks(): AsyncIterable<Uint8Array> {
    yield frame as Uint8Array;
    const hash = createHash('sha256');
    for (let at = 0; at < length;) {
      const n = Math.min(chunk, length - at);
      const read = await storage.read(offset + at, n);
      if (!read.ok || read.value.length !== n) throw new Error('read');
      hash.update(read.value);
      at += n;
      // The last chunk goes only after the digest matched, so a changed extent never completes.
      if (at === length && hash.digest('hex') !== record.sha256) throw new Error('digest');
      yield read.value;
    }
  }
  let reply: ReplyMetadata | null = null;
  let summary: OpenReply | undefined;
  const ticket = deps.runner.enqueue({
    command: 'open',
    job: 0,
    attempt: 1,
    revision: record.revision,
    replyMaxBytes: OPEN_SUMMARY_BYTES,
    body: { maxBytes: OPEN_FRAME_BYTES + length, chunks: chunks() },
    cpuRemainingMicros: deps.limits.own.maintenanceCpuMicros,
    elapsedRemainingMs: deps.limits.own.maintenanceElapsedMs,
    lane: 'job',
    onReply: async (meta, body) => {
      reply = meta;
      if (meta.status !== 'ok') return body.discard();
      const read = await collectBody(body, OPEN_SUMMARY_BYTES);
      if (read.ok) summary = decodeOpenSummary(read.bytes);
    },
  });
  if (ticket === undefined) return null;
  const result = await ticket.done;
  deps.ended('open', result);
  const meta = reply as ReplyMetadata | null;
  if (maintenanceExhausted(result, deps.limits)) return 'over-budget';
  if (result.end !== 'completed' || meta === null || meta.revision !== record.revision) return null;
  return summary !== undefined &&
    summary.revision === record.revision &&
    summary.work.compressedBytes === length
    ? summary
    : null;
}

/** Decodes the held pages of a read against its query. Undefined for any fault. */
export function decodeHeldView(
  pages: readonly Uint8Array[],
  query: ViewQuery,
  maxBytes: number
): ViewPage | undefined {
  let total = 0;
  for (const page of pages) total += page.length;
  if (total > maxBytes) return undefined;
  const bytes = new Uint8Array(total);
  let at = 0;
  for (const page of pages) {
    bytes.set(page, at);
    at += page.length;
  }
  return decodeViewPage(bytes, query);
}
