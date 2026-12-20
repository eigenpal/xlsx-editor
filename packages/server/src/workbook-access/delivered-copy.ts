/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The delivery of one saved copy to the host (task 2.4; server design section 5, "Save and
 * recovery"; sections 7 and 8: each delivery is authorized on its own).
 *
 * - Every read checks the grant at `delivery` and the session, before the pull and after it. A
 *   refusal ends the delivery: the iteration throws a `CopyDeliveryError`, never a short end.
 * - Each chunk reaches the host as an owned copy. The total must equal the length of the header:
 *   a longer copy fails at the first chunk past it, a shorter one at its end.
 * - The delivery ends at the end of the iteration, at a refusal, at a failed or malformed chunk, at
 *   the deadline, at an abort (a close of the session, or the save signal), and at `release()`.
 *   Each end releases the backend copy once and reports to the facade once.
 * - One iteration, one pull at a time. A second iteration, or a pull while one is in flight, is
 *   refused with `busy` and changes nothing.
 */

import type { AuthorityStage } from '../authority/types.ts';
import type { DeliveryRefusal, SavedCopy, SavedCopyStatus } from './copy-types.ts';
import type { AccessFailure } from './types.ts';

/** The error that ends an iteration of a refused delivery. It carries the refusal only. */
export class CopyDeliveryError extends Error {
  readonly failure: AccessFailure;
  readonly stage: AuthorityStage;
  constructor(refusal: DeliveryRefusal) {
    super(`copy delivery refused: ${refusal.failure}`);
    this.name = 'CopyDeliveryError';
    this.failure = refusal.failure;
    this.stage = refusal.stage;
  }
}

export interface CopyDeliveryOptions {
  readonly status: SavedCopyStatus;
  /** The backend chunks, iterated once. */
  readonly chunks: AsyncIterable<Uint8Array>;
  /** Releases the backend copy. Called once. */
  readonly release: () => unknown;
  readonly deadlineMs: number;
  /** The delivery check of the grant and the session, or the refusal that it found. */
  check(): DeliveryRefusal | null;
  /** Aborted at a close of the session: the delivery ends with `session-closed`. */
  readonly session: AbortSignal;
  /** The save signal of the host: the delivery ends with `cancelled`. */
  readonly signal: AbortSignal;
  /** One chunk reached the host. */
  delivered(bytes: number): void;
  /** The delivery ended. `release` is the release of the backend copy, which never rejects. */
  ended(complete: boolean, release: Promise<void>): void;
}

const STOPPED = Symbol('stopped');

/** The host side of a saved copy. */
export function deliverCopy(options: CopyDeliveryOptions): SavedCopy {
  const { status } = options;
  let ended = false;
  let refusal: DeliveryRefusal | null = null;
  let reading = false;
  let iterated = false;
  let total = 0;
  let released: Promise<void> = Promise.resolve();
  let wake!: (value: typeof STOPPED) => void;
  const stopped = new Promise<typeof STOPPED>((settle) => {
    wake = settle;
  });

  async function* pull(): AsyncGenerator<Uint8Array> {
    for await (const chunk of options.chunks) yield chunk;
  }
  const inner = pull();

  const onSession = () => stop({ failure: 'session-closed', stage: 'delivery' });
  const onSignal = () => stop({ failure: 'cancelled', stage: 'delivery' });

  function end(complete: boolean, why: DeliveryRefusal | null): void {
    if (ended) return;
    ended = true;
    refusal = why;
    clearTimeout(timer);
    options.session.removeEventListener('abort', onSession);
    options.signal.removeEventListener('abort', onSignal);
    wake(STOPPED);
    // A pull in flight keeps the generator busy: its return is queued, never awaited.
    inner.return(undefined).catch(() => undefined);
    let releasing: Promise<unknown>;
    try {
      releasing = Promise.resolve(options.release());
    } catch (error) {
      releasing = Promise.reject(error);
    }
    released = releasing.then(
      () => undefined,
      () => undefined
    );
    options.ended(complete, released);
  }

  function stop(why: DeliveryRefusal): void {
    end(false, why);
  }

  const refused = async (): Promise<never> => {
    // When the host catches this refusal it can retry or close immediately.
    await released;
    throw new CopyDeliveryError(refusal ?? { failure: 'delivery-failed', stage: 'delivery' });
  };

  const timer = setTimeout(
    () => stop({ failure: 'delivery-expired', stage: 'delivery' }),
    options.deadlineMs
  );
  if (options.session.aborted) onSession();
  else if (options.signal.aborted) onSignal();
  else {
    options.session.addEventListener('abort', onSession, { once: true });
    options.signal.addEventListener('abort', onSignal, { once: true });
  }

  /** Stops with `why` when the check refuses. */
  const checked = (): boolean => {
    const denied = options.check();
    if (denied !== null) stop(denied);
    // A grant callback can cancel or close the session before it returns.
    return !ended && denied === null;
  };

  async function next(): Promise<IteratorResult<Uint8Array, undefined>> {
    if (ended) {
      if (refusal === null) return { done: true, value: undefined };
      return refused();
    }
    if (reading) throw new CopyDeliveryError({ failure: 'busy', stage: 'delivery' });
    reading = true;
    try {
      if (!checked()) return refused();
      let step: IteratorResult<Uint8Array> | typeof STOPPED;
      try {
        step = await Promise.race([inner.next(), stopped]);
      } catch {
        // The supervisor can observe a grant change during the slot read.
        // Preserve that decision even when the iterator throws before it yields.
        if (!ended) stop(options.check() ?? { failure: 'delivery-failed', stage: 'delivery' });
        return refused();
      }
      if (ended || step === STOPPED) return refused();
      // Checked again after the pull: a revocation during it stops the chunk.
      if (!checked()) return refused();
      if (step.done) {
        if (total !== status.bytes) {
          stop({ failure: 'delivery-failed', stage: 'delivery' });
          return refused();
        }
        end(true, null);
        await released;
        return { done: true, value: undefined };
      }
      const chunk: unknown = step.value;
      let copy: Uint8Array;
      try {
        if (!(chunk instanceof Uint8Array) || chunk.byteLength === 0) throw new Error('chunk');
        copy = new Uint8Array(chunk);
      } catch {
        stop({ failure: 'delivery-failed', stage: 'delivery' });
        return refused();
      }
      if (copy.byteLength > status.bytes - total) {
        stop({ failure: 'delivery-failed', stage: 'delivery' });
        return refused();
      }
      total += copy.byteLength;
      options.delivered(copy.byteLength);
      return { done: false, value: copy };
    } finally {
      reading = false;
    }
  }

  const iterator: AsyncIterator<Uint8Array, undefined> = Object.freeze({
    next,
    async return(): Promise<IteratorResult<Uint8Array, undefined>> {
      // A host that leaves the iteration early can immediately save again.
      if (!ended) stop({ failure: 'cancelled', stage: 'delivery' });
      await released;
      return { done: true, value: undefined };
    },
  });
  const busy: AsyncIterator<Uint8Array, undefined> = Object.freeze({
    async next(): Promise<IteratorResult<Uint8Array, undefined>> {
      throw new CopyDeliveryError({ failure: 'busy', stage: 'delivery' });
    },
  });

  return Object.freeze({
    status,
    chunks: Object.freeze({
      [Symbol.asyncIterator]: (): AsyncIterator<Uint8Array, undefined> => {
        if (iterated) return busy;
        iterated = true;
        return iterator;
      },
    }),
    async release(): Promise<void> {
      if (!ended) stop({ failure: 'cancelled', stage: 'delivery' });
      await released;
    },
    refusal: () => refusal,
  });
}
