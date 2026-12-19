/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Bounded operational counters and per-job records of the Linux executor
 * (server-workbook-calculation, diagnostics.md, "Account for each boundary", "Supervisor", and
 * task 8.1).
 *
 * Every field is a number or a fixed code. A record holds run-local ordinals only: no tenant,
 * workbook, session or request identifier, no path, no worker output and no host detail. The
 * memory use is fixed: counters are a flat record, and finished job records stay in a ring of
 * `JOB_RING_SIZE`. Enforcement never reads these values, so a reader that stops reading cannot
 * delay a kill or a cleanup.
 */
import {
  CLEANUP_CODES,
  type CleanupCode,
  EXIT_ATTRIBUTIONS,
  type ExitAttribution,
  KILL_REASONS,
  type KillReason,
  REAP_CODES,
  REFUSAL_CODES,
  type ReapCode,
  type RefusalCode,
  type RunState,
  type WorkerPhase,
  zeroCounts,
} from './codes';

export const JOB_RING_SIZE = 32;

/** One job attempt as the supervisor saw it. Readings are `null` when unavailable. */
export interface JobRecord {
  readonly job: number;
  readonly attempt: number;
  /** Executor ordinal of the worker, or 0 before one is allocated. */
  readonly worker: number;
  readonly state: RunState;
  /** Last phase that the worker confirmed. It survives the loss of the worker. */
  readonly phase: WorkerPhase;
  readonly refusal: RefusalCode | null;
  readonly kill: KillReason | null;
  readonly attribution: ExitAttribution | null;
  readonly cleanup: CleanupCode;
  /** Monotonic milliseconds from the launch request to release. */
  readonly launchMs: number | null;
  /** Monotonic milliseconds from release to the observed exit. */
  readonly runMs: number | null;
  /** Monotonic milliseconds from the cancellation request to its acknowledgement. */
  readonly cancelAckMs: number | null;
  /** Group readings after exit, from outside the worker. */
  readonly cpuMicros: number | null;
  readonly memoryPeakBytes: number | null;
  readonly oomKills: number | null;
  readonly pidsPeak: number | null;
  /**
   * The `max` count of `pids.events` after exit. A separate observation: it is never an exit
   * attribution, because a refused fork does not prove why the worker stopped.
   */
  readonly pidsMaxEvents: number | null;
  readonly cpuThrottled: number | null;
  /** The payload result, a non-negative integer, when it completed. */
  readonly result: number | null;
  readonly stdoutBytes: number;
  /** Error output is counted and discarded. It never reaches a record. */
  readonly stderrBytes: number;
}

export function emptyJobRecord(job: number, attempt: number): JobRecord {
  return {
    job,
    attempt,
    worker: 0,
    state: 'launching',
    phase: 'none',
    refusal: null,
    kill: null,
    attribution: null,
    cleanup: 'pending',
    launchMs: null,
    runMs: null,
    cancelAckMs: null,
    cpuMicros: null,
    memoryPeakBytes: null,
    oomKills: null,
    pidsPeak: null,
    pidsMaxEvents: null,
    cpuThrottled: null,
    result: null,
    stdoutBytes: 0,
    stderrBytes: 0,
  };
}

export interface CounterSnapshot {
  readonly launchRequests: number;
  readonly releases: number;
  readonly refusals: Readonly<Record<RefusalCode, number>>;
  readonly exits: Readonly<Record<ExitAttribution, number>>;
  readonly kills: Readonly<Record<KillReason, number>>;
  readonly cleanups: Readonly<Record<CleanupCode, number>>;
  readonly reaps: Readonly<Record<ReapCode, number>>;
  readonly slotsInUse: number;
  readonly slotsPeak: number;
  readonly quarantinedSlots: number;
  readonly cancelRequests: number;
  readonly cancelAcks: number;
  readonly cancelAckMsMax: number;
  /** Kills where no `cgroup.kill` write succeeded. Cleanup then stops the worker by force. */
  readonly killWriteFailures: number;
  readonly stdoutBytes: number;
  readonly stderrBytesDiscarded: number;
  readonly cpuMicrosTotal: number;
  readonly memoryPeakMaxBytes: number;
  readonly jobs: readonly JobRecord[];
}

const add = (a: number, b: number): number => Math.min(Number.MAX_SAFE_INTEGER, a + b);

export class IsolationCounters {
  launchRequests = 0;
  releases = 0;
  readonly refusals = zeroCounts(REFUSAL_CODES);
  readonly exits = zeroCounts(EXIT_ATTRIBUTIONS);
  readonly kills = zeroCounts(KILL_REASONS);
  readonly cleanups = zeroCounts(CLEANUP_CODES);
  readonly reaps = zeroCounts(REAP_CODES);
  slotsInUse = 0;
  slotsPeak = 0;
  quarantinedSlots = 0;
  cancelRequests = 0;
  cancelAcks = 0;
  cancelAckMsMax = 0;
  killWriteFailures = 0;
  stdoutBytes = 0;
  stderrBytesDiscarded = 0;
  cpuMicrosTotal = 0;
  memoryPeakMaxBytes = 0;
  readonly #ring: JobRecord[] = [];

  bump<K extends string>(table: Record<K, number>, key: K): void {
    table[key] = add(table[key], 1);
  }

  addBytes(kind: 'stdout' | 'stderr', n: number): void {
    if (kind === 'stdout') this.stdoutBytes = add(this.stdoutBytes, n);
    else this.stderrBytesDiscarded = add(this.stderrBytesDiscarded, n);
  }

  /** Keep a finished record. The oldest one leaves the ring first. */
  finish(record: JobRecord): void {
    if (record.cpuMicros !== null) this.cpuMicrosTotal = add(this.cpuMicrosTotal, record.cpuMicros);
    if (record.memoryPeakBytes !== null)
      this.memoryPeakMaxBytes = Math.max(this.memoryPeakMaxBytes, record.memoryPeakBytes);
    if (record.cancelAckMs !== null)
      this.cancelAckMsMax = Math.max(this.cancelAckMsMax, record.cancelAckMs);
    this.#ring.push(Object.freeze({ ...record }));
    if (this.#ring.length > JOB_RING_SIZE) this.#ring.shift();
  }

  /** A frozen copy. `active` adds the records of running jobs. */
  snapshot(active: readonly JobRecord[] = []): CounterSnapshot {
    const copy = <K extends string>(t: Record<K, number>): Readonly<Record<K, number>> =>
      Object.freeze({ ...t });
    return Object.freeze({
      launchRequests: this.launchRequests,
      releases: this.releases,
      refusals: copy(this.refusals),
      exits: copy(this.exits),
      kills: copy(this.kills),
      cleanups: copy(this.cleanups),
      reaps: copy(this.reaps),
      slotsInUse: this.slotsInUse,
      slotsPeak: this.slotsPeak,
      quarantinedSlots: this.quarantinedSlots,
      cancelRequests: this.cancelRequests,
      cancelAcks: this.cancelAcks,
      cancelAckMsMax: this.cancelAckMsMax,
      killWriteFailures: this.killWriteFailures,
      stdoutBytes: this.stdoutBytes,
      stderrBytesDiscarded: this.stderrBytesDiscarded,
      cpuMicrosTotal: this.cpuMicrosTotal,
      memoryPeakMaxBytes: this.memoryPeakMaxBytes,
      jobs: Object.freeze([...this.#ring, ...active.map((r) => Object.freeze({ ...r }))]),
    });
  }
}
