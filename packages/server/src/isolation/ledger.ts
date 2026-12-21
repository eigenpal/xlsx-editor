/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The CPU ledger of jobs across attempts (server-workbook-calculation, design section 6: "Charge
 * CPU across retries ... Never reset a budget"). It holds at most `capacity` jobs. A full ledger
 * refuses a new job, so a retry never starts with a fresh budget. The dispatcher frees an entry
 * with `forget` when the job is terminal and no attempt is in flight. Keys are run-local job
 * ordinals in a `Map`, so no outside key reaches an object prototype.
 */
import type { OperationRefusal } from './codes';

interface Entry {
  cpuMicros: number;
  lastAttempt: number;
  inFlight: boolean;
}

export class JobLedger {
  readonly #capacity: number;
  readonly #entries = new Map<number, Entry>();

  constructor(capacity: number) {
    this.#capacity = capacity;
  }

  get size(): number {
    return this.#entries.size;
  }

  /** CPU charged to a job by earlier attempts. */
  charged(job: number): number {
    return this.#entries.get(job)?.cpuMicros ?? 0;
  }

  /** Reserve one attempt. Returns a refusal, or `null` when the attempt may begin. */
  open(job: number, attempt: number): OperationRefusal | null {
    const e = this.#entries.get(job);
    if (e === undefined) {
      if (this.#entries.size >= this.#capacity) return 'job-ledger-full';
      this.#entries.set(job, { cpuMicros: 0, lastAttempt: attempt, inFlight: true });
      return null;
    }
    if (e.inFlight) return 'job-in-flight';
    if (attempt <= e.lastAttempt) return 'attempt-not-newer';
    e.lastAttempt = attempt;
    e.inFlight = true;
    return null;
  }

  /** End an attempt and charge its CPU. The charge saturates; it never decreases. */
  close(job: number, cpuMicros: number): number {
    const e = this.#entries.get(job);
    if (e === undefined) return 0;
    e.inFlight = false;
    e.cpuMicros = Math.min(Number.MAX_SAFE_INTEGER, e.cpuMicros + Math.max(0, cpuMicros));
    return e.cpuMicros;
  }

  /** Free a terminal job. Refused while an attempt is in flight. */
  forget(job: number): boolean {
    const e = this.#entries.get(job);
    if (e === undefined) return true;
    if (e.inFlight) return false;
    this.#entries.delete(job);
    return true;
  }
}
