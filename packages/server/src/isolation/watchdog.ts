/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Independent watchdog decisions for one worker (server-workbook-calculation, design section 6:
 * "Use independent watchdogs for elapsed time, CPU and resident memory. Stop a stalled process
 * group even during parse or save"; "Terminate after 250 ms without cancellation
 * acknowledgement").
 *
 * The decisions use only supervisor readings: the group CPU counter, read from outside, and a
 * monotonic clock. The kernel enforces resident memory through the group limit. A worker message
 * cannot extend a budget. Diagnostics do not drive any decision.
 */
import type { KillReason } from './codes';
import type { JobBudgets } from './limits';

/** Monotonic milliseconds. */
export interface Clock {
  now(): number;
}

/** Timers. A test supplies a manual one. */
export interface Scheduler {
  after(ms: number, fn: () => void): { cancel(): void };
}

/** Consecutive unreadable CPU samples after which the group is killed. */
export const MAX_MISSED_SAMPLES = 3;
/** Interval of the watchdog sampler. */
export const SAMPLE_INTERVAL_MS = 50;

export class WatchdogPolicy {
  readonly #budgets: JobBudgets;
  readonly #releasedAt: number;
  #cancelDeadline: number | null = null;
  #missed = 0;

  readonly #wholeRun: boolean;

  /**
   * `wholeRun` applies the CPU, elapsed and cancellation budgets to the whole worker (single-job
   * mode). A resident worker applies them per operation instead, and keeps only the lost-reading
   * rule here.
   */
  constructor(budgets: JobBudgets, releasedAt: number, wholeRun = true) {
    this.#budgets = budgets;
    this.#releasedAt = releasedAt;
    this.#wholeRun = wholeRun;
  }

  /** Record a cancellation request. Only the first one sets the deadline. */
  cancelRequested(now: number): void {
    if (this.#cancelDeadline === null) this.#cancelDeadline = now + this.#budgets.cancelAckMs;
  }

  cancelAcknowledged(): void {
    this.#cancelDeadline = Number.POSITIVE_INFINITY;
  }

  /** The deadline of an unacknowledged cancellation, or `null`. */
  get cancelDeadline(): number | null {
    return this.#cancelDeadline === null || this.#cancelDeadline === Number.POSITIVE_INFINITY
      ? null
      : this.#cancelDeadline;
  }

  /**
   * Decide from one sample. `cpuMicros` is the group CPU counter, including startup, or `null`
   * when unreadable. Returns the kill reason, or `null` to continue.
   */
  sample(cpuMicros: number | null, now: number): KillReason | null {
    if (cpuMicros === null) {
      this.#missed++;
      if (this.#missed >= MAX_MISSED_SAMPLES) return 'observation-lost';
    } else {
      this.#missed = 0;
      if (this.#wholeRun && cpuMicros >= this.#budgets.cpuMicros) return 'cpu-budget';
    }
    if (!this.#wholeRun) return null;
    if (now - this.#releasedAt >= this.#budgets.elapsedMs) return 'elapsed-budget';
    if (this.#cancelDeadline !== null && now >= this.#cancelDeadline) return 'cancel-timeout';
    return null;
  }
}
