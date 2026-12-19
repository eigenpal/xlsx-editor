/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The monotonic clock of the transport. Every time is in milliseconds. A connection takes a
 * clock, so tests drive the blocked receiver and cancellation timers with a manual clock.
 */

/** A monotonic clock with one-shot timers. `schedule` returns a single-use cancel function. */
export interface TransportClock {
  now(): number;
  schedule(delayMs: number, run: () => void): () => void;
}

/** The process clock: `performance.now()` and unreferenced timers. */
export function systemClock(): TransportClock {
  return {
    now: () => performance.now(),
    schedule(delayMs, run) {
      const timer = setTimeout(run, delayMs);
      (timer as { unref?: () => void }).unref?.();
      return () => clearTimeout(timer);
    },
  };
}

/** A manual clock for tests. Time moves only through `advance`. */
export interface ManualClock extends TransportClock {
  /** Moves time forward and runs each due timer in deadline order. */
  advance(ms: number): void;
  /** Timers that have not run or been cancelled. */
  readonly pending: number;
}

export function createManualClock(start = 0): ManualClock {
  let now = start;
  let nextId = 1;
  const timers = new Map<number, { readonly at: number; readonly run: () => void }>();
  return {
    now: () => now,
    schedule(delayMs, run) {
      const id = nextId++;
      timers.set(id, { at: now + Math.max(0, delayMs), run });
      return () => {
        timers.delete(id);
      };
    },
    advance(ms) {
      const target = now + ms;
      for (;;) {
        let dueId = 0;
        let dueAt = Infinity;
        for (const [id, timer] of timers) {
          if (timer.at <= target && timer.at < dueAt) {
            dueId = id;
            dueAt = timer.at;
          }
        }
        if (dueId === 0) break;
        const timer = timers.get(dueId);
        timers.delete(dueId);
        now = dueAt;
        timer?.run();
      }
      now = target;
    },
    get pending() {
      return timers.size;
    },
  };
}
