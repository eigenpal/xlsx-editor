/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Delivery of a saved copy from the save slot (design section 6, "Storage", one save slot, and
 * sections 7 and 8, authorize each delivery). The supervisor calls `deliverCopy` after the slot
 * sync, the fence and the authority check at publication.
 *
 * - Pull only: each `next()` reads at most `ioChunkBytes` from the slot, copies it, hashes it and
 *   gives the copy. One read at a time; nothing is read ahead.
 * - Authority: before and after each wait, the signal, the lease access, the deadline and
 *   `allowed()` must all still hold, or no byte is given and the iterator rejects.
 * - Integrity: the slot must hold exactly `header.bytes`. The last chunk is held back until the
 *   SHA-256 of every byte read matches `header.sha256` and the lease is released.
 * - One consumer, one iteration. A second iteration or a concurrent `next()` rejects.
 * - Release: the lease is released on every path, once, with no wait for a read in flight: the end, `release()`, `return()`, an
 *   abort, a revocation, a lease loss, a fault, and the deadline, which runs from the call even when
 *   the iteration never starts. `ended` runs once, after the release, with its result.
 *
 * A rejection carries one fixed code as its message, never document bytes.
 */
import { createHash } from 'node:crypto';
import type { SaveLease } from '../residency/manager-types';
import type { RegionAccess } from '../residency/storage-ledger';
import type { TransportClock } from '../transport/clock';
import { encodeSaveHeader } from '../workbook-wire/save';
import type { SavedHeader } from '../workbook-wire/save-types';

export interface CopyDelivery {
  readonly chunks: AsyncIterable<Uint8Array>;
  release(): Promise<void>;
}

export interface DeliveryPlan {
  readonly lease: SaveLease;
  readonly header: SavedHeader;
  readonly ioChunkBytes: number;
  readonly signal: AbortSignal;
  readonly clock: TransportClock;
  readonly timeoutMs: number;
  readonly allowed: () => boolean;
  readonly ended: (released: boolean) => void | Promise<void>;
  readonly observed?: (result: DeliveryObservation) => void;
}

/** Why a delivery stopped. `returned` is the consumer's own early stop, not a fault. */
type Stop =
  | 'invalid'
  | 'aborted'
  | 'timeout'
  | 'revoked'
  | 'lease-lost'
  | 'released'
  | 'read'
  | 'length'
  | 'digest'
  | 'consumed'
  | 'concurrent'
  | 'returned';

export type DeliveryEnd = Stop | 'delivered';

export interface DeliveryObservation {
  readonly outcome: DeliveryEnd;
  readonly released: boolean;
  readonly bytes: number;
}

const DONE: IteratorResult<Uint8Array> = Object.freeze({ done: true, value: undefined });

const fault = (code: Stop): Error => new Error(code);

/**
 * True when the plan can deliver. The header must be a saved header that the canonical codec
 * accepts: it owns the length range (at least one byte), the digest form and every other field.
 */
function validPlan(p: DeliveryPlan): boolean {
  const h = p.header;
  return (
    h !== null &&
    typeof h === 'object' &&
    h.ok === true &&
    encodeSaveHeader(h) !== null &&
    Number.isSafeInteger(p.ioChunkBytes) &&
    p.ioChunkBytes > 0 &&
    typeof p.timeoutMs === 'number' &&
    Number.isFinite(p.timeoutMs) &&
    p.timeoutMs > 0 &&
    typeof p.allowed === 'function' &&
    h.bytes <= p.lease.outputBoundBytes
  );
}

export function deliverCopy(plan: DeliveryPlan): CopyDelivery {
  // Read each field once: a later change to the plan reaches nothing.
  const { lease, header, ioChunkBytes, signal, clock, timeoutMs, allowed, ended } = plan;
  const access = lease.access;
  const observed = plan.observed;
  let delivered = 0;
  let releasedSlot = false;
  let reported = false;
  function report(outcome: DeliveryEnd): void {
    if (reported) return;
    reported = true;
    try {
      observed?.({ outcome, released: releasedSlot, bytes: delivered });
    } catch {
      // Delivery does not depend on the observer.
    }
  }
  const total = header.bytes;
  const expected = header.sha256;
  const hash = createHash('sha256');
  let offset = 0;
  /** A verified digest alone cannot commit the last chunk. A stop can still win during release. */
  let finalPending = false;
  let stop: Stop | null | undefined;
  let ending: Promise<boolean> | null = null;
  let inflight: Promise<unknown> | null = null;
  let iterated = false;
  let cancelTimer: (() => void) | null = null;

  const onAbort = () => void finish('aborted');

  /**
   * Stops the delivery once, releases the lease, then calls `ended`. It does not wait for a read in
   * flight, so a read that never settles cannot hold the slot: that read gives no byte, because
   * every read checks `stop` after its wait.
   */
  function finish(reason: Stop | null): Promise<boolean> {
    if (ending !== null) {
      if (finalPending && stop === null && reason !== null) stop = reason;
      return ending;
    }
    stop = reason;
    finalPending = reason === null;
    // Install the end promise before a synchronous store callback can stop us.
    ending = Promise.resolve().then(async () => {
      let released = false;
      try {
        released = (await lease.release()).ok === true;
      } catch {
        released = false;
      }
      cancelTimer?.();
      cancelTimer = null;
      signal.removeEventListener('abort', onAbort);
      try {
        await ended(released);
      } catch {
        // The callback of the owner cannot change the outcome.
      }
      releasedSlot = released;
      // The final read still needs its post-release grant. It reports its own outcome.
      if (reason !== null) report(reason);
      return released;
    });
    return ending;
  }

  /** The first reason that the delivery cannot give a byte now, or null. */
  function check(): Stop | null {
    if (stop !== undefined) return stop ?? 'released';
    if (signal.aborted) return 'aborted';
    if (access.revoked) return 'lease-lost';
    const permitted = granted();
    if (signal.aborted) return 'aborted';
    if (stop !== undefined) return stop ?? 'released';
    if (!permitted) return 'revoked';
    if (access.revoked) return 'lease-lost';
    if (access.size !== total) return 'length';
    return null;
  }

  /** The live grant of the owner. A throw is a refusal. */
  function granted(): boolean {
    try {
      return allowed() === true;
    } catch {
      return false;
    }
  }

  /** A refusal after the lease was released: later calls refuse with the same code. */
  function late(reason: Stop): never {
    stop = reason;
    report(reason);
    throw fault(reason);
  }

  async function refuse(reason: Stop): Promise<never> {
    await finish(reason);
    throw fault(reason);
  }

  /**
   * After a stop, once the release has ended: the consumer's own stop ends the iteration, any other
   * stop rejects. So a caller never sees a refusal while the slot is still held.
   */
  async function stopped(): Promise<IteratorResult<Uint8Array>> {
    if (ending !== null) await ending;
    if (stop === null || stop === 'returned') return DONE;
    throw fault(stop ?? 'released');
  }

  async function next(): Promise<IteratorResult<Uint8Array>> {
    if (inflight !== null) {
      // A second read while one runs: the consumer broke the one-reader rule. Both reads refuse,
      // also while the last chunk waits for its release.
      if (ending === null) await finish('concurrent');
      else {
        stop = 'concurrent';
        await ending;
      }
      throw fault('concurrent');
    }
    if (stop !== undefined) return stopped();
    const before = check();
    if (before !== null) return refuse(before);
    // A valid plan has at least one byte, and a copy ends with its last chunk.
    if (offset >= total) return refuse('length');
    const n = Math.min(ioChunkBytes, total - offset);
    let result: Awaited<ReturnType<RegionAccess['read']>>;
    try {
      const read = access.read(offset, n);
      inflight = read;
      result = await read;
    } catch {
      inflight = null;
      return refuse('read');
    }
    inflight = null;
    if (stop !== undefined) return stopped();
    const after = check();
    if (after !== null) return refuse(after);
    if (!result.ok || result.value.byteLength !== n) return refuse('read');
    // A copy: the reader may reuse its buffer, and the consumer owns what it receives.
    const chunk = Uint8Array.from(result.value);
    hash.update(chunk);
    offset += n;
    if (offset < total) {
      delivered = offset;
      return { done: false, value: chunk };
    }
    // The last chunk: the whole copy must match before any of it counts as delivered.
    if (hash.digest('hex') !== expected) return refuse('digest');
    // A lease lost before its release means the slot was no longer ours: withhold the chunk.
    const releasing = finish(null);
    inflight = releasing;
    const released = await releasing;
    inflight = null;
    // A concurrent read during the release refuses this read too.
    if (stop !== null && stop !== undefined) return late(stop);
    if (!released) return late('lease-lost');
    // The lease is released; the grant must still hold for the bytes to leave.
    if (signal.aborted) return late('aborted');
    // The host can cancel synchronously while checking its grant.
    const permitted = granted();
    if (signal.aborted) return late('aborted');
    if (!permitted) return late('revoked');
    finalPending = false;
    if (stop !== null && stop !== undefined) return late(stop);
    delivered = offset;
    report('delivered');
    return { done: false, value: chunk };
  }

  async function stopEarly(): Promise<IteratorResult<Uint8Array>> {
    await finish('returned');
    return DONE;
  }

  const iterator: AsyncIterator<Uint8Array> = {
    next,
    return: stopEarly,
    throw: async () => {
      await finish('returned');
      return DONE;
    },
  };

  const chunks: AsyncIterable<Uint8Array> = {
    [Symbol.asyncIterator](): AsyncIterator<Uint8Array> {
      if (!iterated) {
        iterated = true;
        return iterator;
      }
      // One consumer: a second iteration gives no byte and ends the delivery.
      void finish('consumed');
      return {
        next: async () => {
          await finish('consumed');
          throw fault('consumed');
        },
        return: async () => DONE,
      };
    },
  };

  if (!validPlan(plan)) {
    void finish('invalid');
  } else if (signal.aborted) {
    void finish('aborted');
  } else {
    signal.addEventListener('abort', onAbort, { once: true });
    cancelTimer = clock.schedule(timeoutMs, () => void finish('timeout'));
  }

  return {
    chunks,
    release: async () => {
      await finish('released');
    },
  };
}
