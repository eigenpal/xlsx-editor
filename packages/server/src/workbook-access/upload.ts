/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The guarded upload. The facade gives the backend this iterable instead of the host's own.
 *
 * - `check` asks the authority at `staging` and checks that the session is still opening: once
 *   before the host iterator factory runs, then right before each pull and again after it. The
 *   check itself can run host callbacks, such as the clock, so its result covers them. A refusal
 *   stops the upload and returns the host iterator.
 * - The host iterator's `return` and then `next` are read once, when the iterator is set up, and
 *   bound to it. Accessors on them run at that time, before the check that precedes the first
 *   pull. A setup that fails after the factory calls `return` once.
 *   With two chunks and the end, an upload makes 7 staging checks: 1 before the factory and
 *   2 for each of the 3 pulls.
 * - An abort of `signal` (close or dispose) stops a pending pull at once and returns the host
 *   iterator. The host `return` is called, never awaited: a host that never settles cannot hold
 *   the session open.
 * - Each chunk must be a `Uint8Array` of 1 to `maxChunkBytes` bytes. The type and the length come
 *   from the internal slots, before any copy. Empty chunks are refused, so the number of pulls is
 *   at most `declaredBytes + 1`. The running total must stay at or below `declaredBytes`.
 * - The upload is complete only when the host reports its end and the total equals
 *   `declaredBytes`. A backend that stops early, even at exactly `declaredBytes`, is incomplete.
 * - The backend gets a copy of each chunk. A later change of the host buffer cannot reach it.
 * - A fault of the host stream is the typed refusal `upload-failed`, never a rejection.
 * - The iterable is single use: a second iteration throws.
 *
 * The facade never reads the bytes: it counts and copies them only.
 */

import type { AuthorityStage } from '../authority/types.ts';
import type { AccessFailure, BackendUpload } from './types.ts';

export interface UploadRefusal {
  readonly failure: AccessFailure;
  readonly stage: AuthorityStage;
}

/** Thrown into the backend's loop when the facade stops the upload. Carries no data. */
export class UploadStopped extends Error {
  constructor() {
    super('The upload was stopped by the access boundary.');
    this.name = 'UploadStopped';
  }
}

export interface GuardedUpload {
  readonly upload: BackendUpload;
  /** The first refusal, or `null`. Read after the backend returns. */
  refusal(): UploadRefusal | null;
  /** True when the host reported its end, every declared byte arrived and nothing was refused. */
  complete(): boolean;
  /** Stops listening for an abort and returns the host iterator if it did not end. */
  finish(): void;
}

// Intrinsics, read once: an own property or a later change of a prototype cannot fake them.
const TYPED_ARRAY = Object.getPrototypeOf(Uint8Array.prototype) as object;
const tagOf = Object.getOwnPropertyDescriptor(TYPED_ARRAY, Symbol.toStringTag)!.get!;
const byteLengthOf = Object.getOwnPropertyDescriptor(TYPED_ARRAY, 'byteLength')!.get!;
const Bytes = Uint8Array;
const setBytes = Uint8Array.prototype.set;

/** The byte length of a `Uint8Array` (or a subclass), or -1 for any other value. */
function byteLength(value: unknown): number {
  if (Reflect.apply(tagOf, value, []) !== 'Uint8Array') return -1;
  return Reflect.apply(byteLengthOf, value, []) as number;
}

/** A host iterator with its `next` and `return` read once and bound. */
interface HostIterator {
  next(): unknown;
  close: (() => unknown) | null;
}

/**
 * Calls a host `return` once. A throw or a rejection is contained, and a pending promise is never
 * awaited: a host that never settles cannot hold the session.
 */
function release(close: (() => unknown) | null): void {
  if (close === null) return;
  try {
    const returned: unknown = close();
    if (returned !== undefined) Promise.resolve(returned).catch(() => undefined);
  } catch {
    // A host fault. The upload is over either way.
  }
}

/**
 * Sets up the host iterator. `return` is read first, right after the factory, so a setup that
 * fails later still releases the host iterator: once, with the iterator as receiver.
 */
function setUp(source: AsyncIterable<Uint8Array>): HostIterator {
  const created: unknown = source[Symbol.asyncIterator]();
  if (typeof created !== 'object' || created === null) throw new TypeError('No host iterator.');
  const returnMethod: unknown = (created as { return?: unknown }).return;
  const close =
    typeof returnMethod === 'function'
      ? () => Reflect.apply(returnMethod, created, []) as unknown
      : null;
  let next: unknown;
  try {
    next = (created as { next?: unknown }).next;
  } catch (error) {
    release(close);
    throw error;
  }
  if (typeof next !== 'function') {
    release(close);
    throw new TypeError('The host iterator has no next.');
  }
  return { next: () => Reflect.apply(next, created, []) as unknown, close };
}

export function guardUpload(
  source: AsyncIterable<Uint8Array>,
  declaredBytes: number,
  maxChunkBytes: number,
  check: () => UploadRefusal | null,
  onChunk: (bytes: number) => void,
  signal: AbortSignal
): GuardedUpload {
  let iterator: HostIterator | null = null;
  let started = false;
  /** No more pulls. */
  let done = false;
  /** The host reported its end. */
  let ended = false;
  let hostClosed = false;
  let total = 0;
  let stopped: UploadRefusal | null = null;
  const pending = new Set<(reason: unknown) => void>();

  const closeHost = (): void => {
    if (hostClosed || ended || iterator === null) return;
    hostClosed = true;
    release(iterator.close);
  };

  /** Ends every pull in flight at once. A late host reply then reaches no reader. */
  const dropPending = (): void => {
    for (const reject of pending) reject(new UploadStopped());
    pending.clear();
  };

  const halt = (refusal: UploadRefusal): void => {
    stopped ??= refusal;
    done = true;
    closeHost();
    dropPending();
  };

  const stop = (refusal: UploadRefusal): never => {
    halt(refusal);
    throw new UploadStopped();
  };

  const onAbort = (): void => {
    if (!done) halt({ failure: 'session-closed', stage: 'staging' });
  };
  signal.addEventListener('abort', onAbort, { once: true });
  if (signal.aborted) onAbort();

  /** One host pull that an abort can end at once. */
  const pull = (host: HostIterator): Promise<IteratorResult<unknown>> =>
    new Promise<IteratorResult<unknown>>((resolve, reject) => {
      pending.add(reject);
      // The host result is checked field by field after the pull.
      Promise.resolve(host.next() as IteratorResult<unknown>)
        .then(resolve, reject)
        .finally(() => pending.delete(reject));
    });

  const next = async (): Promise<IteratorResult<Uint8Array>> => {
    if (done) {
      if (stopped !== null) throw new UploadStopped();
      return { done: true, value: undefined };
    }
    if (iterator === null) {
      // The grant and the session are checked before any host upload code runs.
      const ready = check();
      if (ready !== null) return stop(ready);
      // The factory and the accessors of `next` and `return` are host code. A close or
      // revocation inside them is seen by the check below, which then returns the new iterator
      // once and never pulls.
      try {
        iterator = setUp(source);
      } catch {
        return stop({ failure: 'upload-failed', stage: 'staging' });
      }
    }
    // One staging check right before each pull, after any host code that ran since the last.
    const before = check();
    if (before !== null) return stop(before);
    let result: unknown;
    try {
      result = await pull(iterator);
    } catch {
      if (done) throw new UploadStopped();
      return stop({ failure: 'upload-failed', stage: 'staging' });
    }
    if (done) throw new UploadStopped();
    // As the async iteration protocol: `done` is read first, once, as a boolean, and `value` is
    // read only for a chunk. The value of the final result is never read.
    let end: boolean;
    let value: unknown;
    try {
      if (typeof result !== 'object' || result === null) throw new TypeError('No result.');
      end = Boolean((result as { done?: unknown }).done);
      // The `done` getter is host code: a close inside it ends the upload before `value` is read.
      if (!end && !done) value = (result as { value?: unknown }).value;
    } catch {
      if (done) throw new UploadStopped();
      return stop({ failure: 'upload-failed', stage: 'staging' });
    }
    if (done) throw new UploadStopped();
    // The host reported its end: its iterator is finished and is never returned.
    if (end) ended = true;
    const after = check();
    if (after !== null) return stop(after);
    if (end) {
      done = true;
      if (total !== declaredBytes) return stop({ failure: 'upload-incomplete', stage: 'staging' });
      return { done: true, value: undefined };
    }
    const length = byteLength(value);
    if (length < 0 || length > maxChunkBytes) {
      return stop({ failure: 'upload-chunk-too-large', stage: 'staging' });
    }
    if (length === 0) return stop({ failure: 'upload-chunk-empty', stage: 'staging' });
    if (length > declaredBytes - total) {
      return stop({ failure: 'upload-too-large', stage: 'staging' });
    }
    // The copy is made only after the checks, and the host can no longer change it.
    const copy = new Bytes(length);
    Reflect.apply(setBytes, copy, [value]);
    total += length;
    onChunk(length);
    return { done: false, value: copy };
  };

  const chunks: AsyncIterable<Uint8Array> = {
    [Symbol.asyncIterator](): AsyncIterator<Uint8Array> {
      if (started) throw new Error('The upload can be read once.');
      started = true;
      return {
        next,
        async return(): Promise<IteratorResult<Uint8Array>> {
          done = true;
          closeHost();
          dropPending();
          return { done: true, value: undefined };
        },
      };
    },
  };

  return {
    upload: Object.freeze({ declaredBytes, chunks }),
    refusal: () => stopped,
    complete: () => ended && stopped === null && total === declaredBytes,
    finish() {
      signal.removeEventListener('abort', onAbort);
      done = true;
      closeHost();
      dropPending();
    },
  };
}
