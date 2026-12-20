/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * A resident worker: one released worker that runs consecutive operations, one at a time
 * (server-workbook-calculation, design section 6: "Charge CPU across retries", "Use independent
 * watchdogs for elapsed time, CPU and resident memory", "Terminate after 250 ms without
 * cancellation acknowledgement", and the five minute idle limit).
 *
 * The worker run keeps launch, the release barrier, outside readings, kills, attribution and
 * verified cleanup. This class keeps the operations:
 *
 * - `begin` refuses unless the worker is idle and the job may start. The budget of an operation is
 *   the job budget less the CPU that the shared ledger charged to earlier attempts. The caller can
 *   only lower it further. The CPU baseline is read from outside before the worker gets `B`.
 * - Each watchdog tick reads the CPU counter of the worker group from outside, with a bound. The
 *   operation is killed when its CPU, its elapsed time or an unacknowledged cancellation crosses
 *   its budget. The tick decides before any diagnostic reading, and a slow or stuck diagnostic
 *   reading never delays a later tick. A worker message never extends a budget, and the heap
 *   value that the worker reports is a diagnostic only.
 * - Memory readings arrive apart from the tick. Each one belongs to the operation that was current
 *   when it started. A zero, unreadable, missed or late reading never counts as a good one. Each
 *   reading has a start ordinal, so a caller can ask for a reading that started after a mark.
 *   Taking a record changes nothing.
 * - Protective resident ceilings cover the whole worker life: total CPU and wall time. Near a
 *   ceiling the record advises a recycle. At a ceiling an idle worker shuts down and a busy worker
 *   is killed. An idle worker shuts down after the idle limit.
 * - `pids.events` is an observation. It is reported, never used as the cause of an exit.
 * - Worker open diagnostics (diagnostics.md, "Worker open": page faults and peak memory) are
 *   evidence only: an operation asks for them with `boundaryDiagnostics`. They come from its two
 *   boundary readings only, never from a tick: `memory.peak` and the `memory.stat` fault counters
 *   of the worker group, read from outside next to the CPU baseline and the end CPU. They never
 *   refuse, kill or charge. ECMA-376 is silent on process resources; design section 6 makes these
 *   project decisions.
 */
import type { ByteLink } from './byte-link';
import type { GroupUsage, MemoryFaults } from './cgroup';
import {
  type CleanupCode,
  type ExitAttribution,
  type KillReason,
  OPERATION_STATUSES,
  type OperationRefusal,
  type OperationStatus,
  type RecycleReason,
  type RefusalCode,
  type Result,
  err,
  ok,
  zeroCounts,
} from './codes';
import { DONE_CANCELLED, DONE_OK, PHASE_WORKING, type WorkerMessage } from './control';
import type { JobRecord } from './counters';
import type { JobLedger } from './ledger';
import { RECYCLE_ADVICE_PERCENT } from './limits';
import { isPositiveOrdinal } from './naming';
import { type ProvenIsolation, isExecutorProof } from './proof';
import type { Clock, Scheduler } from './watchdog';

/** The test-only meter switch: see `gate.ts`. A normal build folds each guard to `false`. */
declare const __XLSX_TEST_METER__: boolean | undefined;
import type {
  BoundaryReading,
  ResidentHooks,
  TickAction,
  TickReadings,
  WorkerOutcome,
  WorkerRun,
} from './worker-run';

export type ResidentState = 'launching' | 'idle' | 'busy' | 'stopping' | 'ended';

/** The answer of `ResidentWorker.enforceCancel`. */
export type CancelVerdict = 'stopping' | 'pending' | 'none';

/** `recycle-soon`: the worker neared a resident ceiling. Checkpoint, then recycle, when idle. */
export type ResidentPressure = 'none' | 'recycle-soon';

/** The last phase that the worker confirmed for the current operation. */
export type OperationPhase = 'none' | 'working' | 'finishing';

export interface BeginRequest {
  /** Executor job ordinal. A retry keeps its job and uses a higher attempt. */
  readonly job: number;
  readonly attempt: number;
  /** Lower the CPU budget of this operation, in microseconds. It can never raise it. */
  readonly cpuRemainingMicros?: number;
  /** Lower the elapsed budget of this operation, in milliseconds. It can never raise it. */
  readonly elapsedRemainingMs?: number;
  /**
   * Evidence only: also read `memory.peak` and the `memory.stat` fault counters at begin and at
   * end, for the boundary fields of the record. Off by default: an ordinary operation reads only
   * the CPU counter at its boundaries, so these reads never delay its settlement. With it on,
   * settlement also waits for those two bounded reads.
   */
  readonly boundaryDiagnostics?: boolean;
}

/** One operation as the supervisor saw it. Every reading is from outside the worker. */
export interface OperationRecord {
  readonly job: number;
  readonly attempt: number;
  readonly status: OperationStatus;
  /** The kill that ended the operation, when the worker group was killed. */
  readonly kill: KillReason | null;
  readonly phase: OperationPhase;
  /**
   * Group CPU from the baseline to the end of the operation, in microseconds. `null` when the
   * end reading was unavailable; the ledger was then charged the whole operation budget.
   */
  readonly cpuMicros: number | null;
  /** CPU charged to the job over all attempts after this one. */
  readonly jobCpuMicros: number;
  /** The CPU and elapsed budgets that applied to this operation. */
  readonly cpuBudgetMicros: number;
  readonly elapsedBudgetMs: number;
  readonly elapsedMs: number;
  readonly cancelAckMs: number | null;
  /** The non-negative result of a completed operation. */
  readonly result: number | null;
  /** Highest group memory sampled during the operation. Sampled: a short peak can fall between. */
  readonly memoryPeakSampledBytes: number | null;
  /**
   * The `memory.current` readings that started within the operation and arrived before it
   * settled. Zero when no watchdog reading started within it. `null` after any missed reading:
   * an unreadable value, a zero value (not credible for a live worker group), or a reading that
   * started within the operation and had not arrived when the operation settled. Settlement never
   * waits for a reading. A reading that started before the operation, or in another operation,
   * never counts here.
   */
  readonly memorySampleCount?: number | null;
  /** Diagnostic only: the heap that the worker reported at the end, or `null` when missing. */
  readonly heapReportedBytes: number | null;
  /*
   * Boundary diagnostics. A resident worker sets these four fields only for an operation that
   * began with `boundaryDiagnostics`. Absent means not measured, and `null` means unavailable.
   */
  /**
   * `memory.peak` of the worker group read just before the operation began: the exact high-water
   * of the launch and every earlier operation of this worker.
   */
  readonly memoryPeakAtBeginBytes?: number | null;
  /**
   * `memory.peak` read at the end of the operation, or after the exit of a lost worker: the exact
   * group high-water up to that read. When it is above the begin value, this operation raised the
   * high-water, and it is the exact peak of the operation. Otherwise the operation peak is at
   * most the begin value. On a new worker it is the exact peak of launch and this operation.
   */
  readonly memoryPeakAtEndBytes?: number | null;
  /**
   * Page faults (`memory.stat` `pgfault`) charged to the worker group from the begin reading to
   * the end reading. The window also holds idle worker activity, as the CPU charge does. `null`
   * when a reading is missing, a counter went down, or the worker was lost (no read at exit).
   */
  readonly pageFaults?: number | null;
  /** Major page faults (`memory.stat` `pgmajfault`) over the same window, on the same terms. */
  readonly majorPageFaults?: number | null;
}

/** The current state of a resident worker. A copy: holding it holds no worker state. */
export interface ResidentRecord {
  readonly worker: number;
  readonly state: ResidentState;
  /** The job and attempt of the current operation, or `null` when none runs. */
  readonly operation: { readonly job: number; readonly attempt: number } | null;
  readonly operationPhase: OperationPhase;
  /** CPU of the current operation, from outside, at most one sample interval old. */
  readonly operationCpuMicros: number | null;
  /** Group CPU of the whole worker life, from outside, at most one sample interval old. */
  readonly residentCpuMicros: number | null;
  /** Milliseconds since release, and since the end of the last operation. */
  readonly lifetimeMs: number;
  readonly idleMs: number | null;
  /** `memory.current` of the worker group at the last sample. */
  readonly sampledMemoryBytes: number | null;
  /**
   * How many `memory.current` readings succeeded, counted from 0 at start. It increases by one
   * with each successful reading and never decreases. A zero reading is not a success: a running
   * worker group always holds memory, so zero is not credible and changes neither value. When
   * the count did not advance between two records, `sampledMemoryBytes` is the same old reading,
   * not a new measurement: a failed reading keeps the previous value and leaves this count as it
   * was. This count orders arrivals, not starts: a reading that started before a record and
   * arrived after it advances it too. To ask for a reading that started after a moment, use the
   * two start ordinals below.
   */
  readonly memorySampleOrdinal: number;
  /**
   * How many `memory.current` readings started, counted from 0. Take it once as a mark, for
   * example when a load ends. A resident worker always sets it; it is optional only so that a
   * record built elsewhere stays valid.
   */
  readonly memoryReadsStarted?: number;
  /**
   * The start ordinal of the reading that gave `sampledMemoryBytes`, or `null` before one. That
   * reading started after a mark taken from `memoryReadsStarted` exactly when this is greater
   * than the mark. Set with `memoryReadsStarted`.
   */
  readonly sampledMemoryReadOrdinal?: number | null;
  /** `memory.peak` of the worker group over its whole life. */
  readonly workerMemoryPeakBytes: number | null;
  /** Diagnostic only: the last heap value that the worker reported, or `null` when missing. */
  readonly heapReportedBytes: number | null;
  /** `pids.events` `max` count of the worker group. An observation, never a cause. */
  readonly pidsMaxEvents: number | null;
  readonly pressure: ResidentPressure;
  readonly recycle: RecycleReason | null;
  readonly operations: number;
  readonly statuses: Readonly<Record<OperationStatus, number>>;
  readonly last: OperationRecord | null;
  readonly attribution: ExitAttribution | null;
  readonly refusal: RefusalCode | null;
  readonly cleanup: CleanupCode;
}

/** The handle of one operation. `settled` resolves once, after the ledger charged its CPU. */
export interface OperationScope {
  readonly job: number;
  readonly attempt: number;
  /** Ask the operation to stop. Returns false when it already ended or was already cancelled. */
  cancel(): boolean;
  readonly settled: Promise<OperationRecord>;
}

/** The final state of a resident worker, after verified or failed cleanup. */
export interface ResidentOutcome {
  readonly kind: WorkerOutcome['kind'];
  /** `verified`, or the code of a cleanup that left something behind. The slot then stays held. */
  readonly cleanup: CleanupCode;
  readonly record: ResidentRecord;
  readonly worker: JobRecord;
}

export interface ResidentContext {
  readonly ledger: JobLedger;
  readonly clock: Clock;
  readonly scheduler: Scheduler;
  readonly budgets: {
    readonly cpuMicros: number;
    readonly elapsedMs: number;
    readonly launchMs: number;
    readonly cancelAckMs: number;
    readonly residentIdleMs: number;
    readonly residentCpuMicros: number;
    readonly residentLifetimeMs: number;
  };
  readonly memoryBytes: number;
}

interface ActiveOperation {
  readonly seq: number;
  readonly job: number;
  readonly attempt: number;
  readonly cpuBudget: number;
  readonly elapsedBudget: number;
  readonly baseline: number;
  /** The operation asked for boundary diagnostics. */
  readonly diagnostics: boolean;
  readonly peakAtBegin: number | null;
  readonly faultsAtBegin: MemoryFaults | null;
  readonly startedAt: number;
  phase: OperationPhase;
  cpu: number | null;
  memoryPeak: number | null;
  memorySampleCount: number | null;
  /** A `memory.current` reading started within this operation and has not arrived. */
  sampling: boolean;
  heap: number | null;
  cancelAt: number | null;
  cancelAckMs: number | null;
  ending: boolean;
  resolve(r: OperationRecord): void;
}

/** Cancellations sent and not yet acknowledged, oldest first. */
interface PendingCancel {
  readonly seq: number;
  readonly deadline: number;
}

/** Longest queue of unacknowledged cancellations. One operation sends at most one. */
const MAX_PENDING_CANCELS = 4;

const lower = (budget: number, given: number | undefined): number =>
  given === undefined ? budget : Math.min(budget, given);

const validRemaining = (v: unknown): boolean =>
  v === undefined || (typeof v === 'number' && Number.isSafeInteger(v) && v >= 0);

/** Restricts construction to the executor, which owns the run, the ledger and the slots. */
const CONSTRUCT = Symbol('resident');
export const residentConstructToken: typeof CONSTRUCT = CONSTRUCT;

export class ResidentWorker {
  readonly #ctx: ResidentContext;
  readonly #run: WorkerRun;
  readonly #worker: number;
  #state: ResidentState = 'launching';
  #proof: ProvenIsolation | null = null;
  #op: ActiveOperation | null = null;
  #beginning = false;
  #seq = 0;
  #cancels: PendingCancel[] = [];
  #idleSince: number | null = null;
  #residentCpu: number | null = null;
  #memory: number | null = null;
  #memorySamples = 0;
  #memoryPeak: number | null = null;
  #heap: number | null = null;
  #pidsMaxEvents: number | null = null;
  /** How many `memory.current` readings started. Each one takes the next start ordinal. */
  #memoryStarts = 0;
  /** The start ordinal of the `memory.current` reading in flight, or `null`. */
  #memoryInFlight: number | null = null;
  /** The start ordinal of the reading that gave `#memory`, or `null` before one. */
  #memoryFrom: number | null = null;
  #recycle: RecycleReason | null = null;
  #operations = 0;
  readonly #statuses = zeroCounts(OPERATION_STATUSES);
  #last: OperationRecord | null = null;
  #attribution: ExitAttribution | null = null;
  #refusal: RefusalCode | null = null;
  #cleanup: CleanupCode = 'pending';
  #resolveReady!: (r: Result<ProvenIsolation, RefusalCode>) => void;
  /** Resolves with the live proof when the worker takes operations, or with a refusal. */
  readonly ready: Promise<Result<ProvenIsolation, RefusalCode>>;
  /** Resolves after the worker ended and cleanup was verified or failed. */
  readonly outcome: Promise<ResidentOutcome>;

  /** Internal: the executor builds resident workers through `startResident`. */
  constructor(
    token: typeof CONSTRUCT,
    ctx: ResidentContext,
    worker: number,
    makeRun: (hooks: ResidentHooks) => WorkerRun
  ) {
    if (token !== CONSTRUCT) throw new TypeError('ResidentWorker is built by the executor.');
    this.#ctx = ctx;
    this.#worker = worker;
    this.ready = new Promise((resolve) => {
      this.#resolveReady = resolve;
    });
    const hooks: ResidentHooks = {
      message: (m) => this.#message(m),
      tick: (r) => this.#tick(r),
      memoryStart: () => this.#memoryStart(),
      memoryEnd: (token, current, peak) => this.#memoryEnd(token, current, peak),
      memoryMissed: () => this.#memoryMissed(),
      pidsEnd: (count) => this.#pidsEnd(count),
      ended: (attribution, refusal, usage) => this.#ended(attribution, refusal, usage),
    };
    this.#run = makeRun(hooks);
    this.outcome = this.#run.outcome.then((o) => {
      this.#cleanup = o.record.cleanup;
      this.#state = 'ended';
      return Object.freeze({
        kind: o.kind,
        cleanup: o.record.cleanup,
        record: this.record,
        worker: o.record,
      });
    });
  }

  get state(): ResidentState {
    return this.#state;
  }

  /** A frozen copy of the current state. Taking it changes nothing. */
  get record(): ResidentRecord {
    const op = this.#op;
    const released = this.#run.releasedAt;
    const now = this.#ctx.clock.now();
    return Object.freeze({
      worker: this.#worker,
      state: this.#state,
      operation: op === null ? null : Object.freeze({ job: op.job, attempt: op.attempt }),
      operationPhase: op?.phase ?? 'none',
      operationCpuMicros: op?.cpu ?? null,
      residentCpuMicros: this.#residentCpu,
      lifetimeMs: released === null ? 0 : Math.max(0, now - released),
      idleMs: this.#idleSince === null ? null : Math.max(0, now - this.#idleSince),
      sampledMemoryBytes: this.#memory,
      memorySampleOrdinal: this.#memorySamples,
      memoryReadsStarted: this.#memoryStarts,
      sampledMemoryReadOrdinal: this.#memoryFrom,
      workerMemoryPeakBytes: this.#memoryPeak,
      heapReportedBytes: this.#heap,
      pidsMaxEvents: this.#pidsMaxEvents,
      pressure: this.#recycle === null ? 'none' : 'recycle-soon',
      recycle: this.#recycle,
      operations: this.#operations,
      statuses: Object.freeze({ ...this.#statuses }),
      last: this.#last,
      attribution: this.#attribution,
      refusal: this.#refusal,
      cleanup: this.#cleanup,
    });
  }

  /** The byte link of the payload transport. Once, after release; `null` otherwise. */
  transportLink(): ByteLink | null {
    return this.#run.openTransportLink();
  }

  /**
   * Begin one operation. Refuses without sending anything unless the worker is idle, the job and
   * attempt are valid, the job has budget left and the outside CPU baseline is readable.
   */
  async begin(req: BeginRequest): Promise<Result<OperationScope, OperationRefusal>> {
    if (this.#state === 'ended' || this.#state === 'stopping') return err('ended');
    if (this.#state === 'launching') return err('not-ready');
    if (this.#state !== 'idle' || this.#beginning || this.#op !== null) return err('not-idle');
    if (
      req === null ||
      typeof req !== 'object' ||
      !isPositiveOrdinal(req.job) ||
      !isPositiveOrdinal(req.attempt) ||
      !validRemaining(req.cpuRemainingMicros) ||
      !validRemaining(req.elapsedRemainingMs) ||
      (req.boundaryDiagnostics !== undefined && typeof req.boundaryDiagnostics !== 'boolean')
    ) {
      return err('job-invalid');
    }
    const b = this.#ctx.budgets;
    const ledger = this.#ctx.ledger;
    const cpuBudget = lower(
      Math.max(0, b.cpuMicros - ledger.charged(req.job)),
      req.cpuRemainingMicros
    );
    const elapsedBudget = lower(b.elapsedMs, req.elapsedRemainingMs);
    if (cpuBudget <= 0 || elapsedBudget <= 0) return err('job-budget-spent');
    const opened = ledger.open(req.job, req.attempt);
    if (opened !== null) return err(opened);

    this.#beginning = true;
    const diagnostics = req.boundaryDiagnostics === true;
    const begin = await this.#readBoundary(diagnostics);
    const baseline = begin.cpuMicros;
    this.#beginning = false;
    if ((this.#state as ResidentState) !== 'idle') {
      ledger.close(req.job, 0);
      return err('ended');
    }
    if (baseline === null) {
      ledger.close(req.job, 0);
      return err('reading-unavailable');
    }
    if (typeof __XLSX_TEST_METER__ !== 'undefined' && __XLSX_TEST_METER__ === true)
      this.#run.meterBegin(req.job, req.attempt);
    if (!this.#run.sendControl(`B${req.job}:${req.attempt}`)) {
      if (typeof __XLSX_TEST_METER__ !== 'undefined' && __XLSX_TEST_METER__ === true)
        this.#run.meterEnd();
      ledger.close(req.job, 0);
      return err('ended');
    }
    const startedAt = this.#ctx.clock.now();
    let resolve!: (r: OperationRecord) => void;
    const settled = new Promise<OperationRecord>((r) => {
      resolve = r;
    });
    const op: ActiveOperation = {
      seq: ++this.#seq,
      job: req.job,
      attempt: req.attempt,
      cpuBudget,
      elapsedBudget,
      baseline,
      diagnostics,
      peakAtBegin: begin.memoryPeakBytes,
      faultsAtBegin: begin.faults,
      startedAt,
      phase: 'none',
      cpu: 0,
      memoryPeak: null,
      memorySampleCount: 0,
      sampling: false,
      heap: null,
      cancelAt: null,
      cancelAckMs: null,
      ending: false,
      resolve,
    };
    this.#op = op;
    this.#state = 'busy';
    this.#idleSince = null;
    this.#operations = Math.min(Number.MAX_SAFE_INTEGER, this.#operations + 1);
    return ok(
      Object.freeze({
        job: req.job,
        attempt: req.attempt,
        cancel: () => this.#cancel(op),
        settled,
      })
    );
  }

  /**
   * Stop the worker. An idle worker shuts down gracefully; a busy one is killed and its operation
   * settles `interrupted`. The exit attribution is `closed` in both cases. Resolves with the
   * outcome after cleanup.
   */
  close(): Promise<ResidentOutcome> {
    if (this.#state === 'idle') {
      this.#state = 'stopping';
      this.#run.shutdown('closed');
    } else if (this.#state === 'busy') {
      this.#state = 'stopping';
      void this.#run.stopFor('closed');
    } else if (this.#state === 'launching') {
      this.#state = 'stopping';
      void this.#run.close();
    }
    return this.outcome;
  }

  /**
   * Applies the cancellation deadline now, for an owner whose own deadline passed first. The
   * watchdog stays the only judge: this worker kills with `cancel-timeout` only when it sent a
   * cancellation, has no acknowledgement and its own deadline passed. `pending`: a cancellation
   * waits and its deadline has not passed; the watchdog kills at the deadline, the owner waits.
   * `stopping`: the worker already stops or ended for its own reason, or was killed now. `none`:
   * no cancellation waits, so a stop that the owner needs is a requested close.
   */
  enforceCancel(): CancelVerdict {
    if (this.#state === 'ended' || this.#state === 'stopping') return 'stopping';
    if (this.#run.record.kill !== null) return 'stopping';
    const head = this.#cancels[0];
    if (head === undefined) return 'none';
    if (this.#ctx.clock.now() < head.deadline) return 'pending';
    void this.#run.stopFor('cancel-timeout');
    return 'stopping';
  }

  #cancel(op: ActiveOperation): boolean {
    if (this.#op !== op || op.ending || op.cancelAt !== null) return false;
    if (this.#cancels.length >= MAX_PENDING_CANCELS) return false;
    if (!this.#run.sendControl('C')) return false;
    const now = this.#ctx.clock.now();
    op.cancelAt = now;
    this.#cancels.push({ seq: op.seq, deadline: now + this.#ctx.budgets.cancelAckMs });
    // Check at the deadline, not only at the next regular sample.
    this.#ctx.scheduler.after(this.#ctx.budgets.cancelAckMs, () => this.#run.sampleNow());
    return true;
  }

  /** One resident control message. Returns false for a protocol violation. */
  #message(m: WorkerMessage): boolean {
    switch (m.kind) {
      case 'operations-ready': {
        if (this.#state !== 'launching') return false;
        const proof = this.#run.proof;
        if (proof === null || !isExecutorProof(proof)) return false;
        this.#proof = proof;
        this.#state = 'idle';
        this.#idleSince = this.#ctx.clock.now();
        this.#resolveReady(ok(proof));
        return true;
      }
      case 'phase': {
        const op = this.#op;
        if (op === null || op.ending) return false;
        const next: OperationPhase = m.phase === PHASE_WORKING ? 'working' : 'finishing';
        // Phases only move forward.
        if (op.phase === 'finishing' && next === 'working') return false;
        op.phase = next;
        return true;
      }
      case 'heap': {
        const op = this.#op;
        if (op === null || op.ending || op.heap !== null) return false;
        // A heap value above the group limit is impossible: reject it rather than record it.
        if (m.bytes > this.#ctx.memoryBytes) return false;
        op.heap = m.bytes;
        this.#heap = m.bytes;
        return true;
      }
      case 'cancel-ack': {
        const head = this.#cancels.shift();
        if (head === undefined) return false;
        const op = this.#op;
        if (op !== null && op.seq === head.seq && op.cancelAt !== null && op.cancelAckMs === null)
          op.cancelAckMs = Math.max(0, this.#ctx.clock.now() - op.cancelAt);
        return true;
      }
      case 'operation-end': {
        const op = this.#op;
        if (op === null || op.ending) return false;
        op.ending = true;
        if (typeof __XLSX_TEST_METER__ !== 'undefined' && __XLSX_TEST_METER__ === true)
          this.#run.meterEnd();
        const status: OperationStatus =
          m.status === DONE_OK
            ? 'completed'
            : m.status === DONE_CANCELLED && op.cancelAt !== null
              ? 'cancelled'
              : 'failed';
        void this.#finishOperation(op, status, m.status === DONE_OK ? m.value : null);
        return true;
      }
      default:
        return false;
    }
  }

  /** Read the end CPU, charge the ledger and return to idle. The worker stays busy until then. */
  async #finishOperation(
    op: ActiveOperation,
    status: OperationStatus,
    result: number | null
  ): Promise<void> {
    const end = await this.#readBoundary(op.diagnostics);
    if (this.#op !== op) return;
    const cpu = end.cpuMicros === null ? null : Math.max(0, end.cpuMicros - op.baseline);
    this.#settle(op, status, null, cpu, result, end.memoryPeakBytes, end.faults);
    if (this.#state === 'busy') {
      this.#state = 'idle';
      this.#idleSince = this.#ctx.clock.now();
    }
  }

  #settle(
    op: ActiveOperation,
    status: OperationStatus,
    kill: KillReason | null,
    cpu: number | null,
    result: number | null,
    peakAtEnd: number | null,
    faultsAtEnd: MemoryFaults | null
  ): void {
    if (this.#op !== op) return;
    this.#op = null;
    // A reading of this operation that has not arrived is missed: never a good zero count.
    // Settlement never waits for it, and the reading reaches no operation when it arrives.
    if (op.sampling) {
      op.sampling = false;
      op.memorySampleCount = null;
    }
    // Without an end reading, charge the whole budget, so a retry never gets CPU back.
    const charged = cpu ?? op.cpuBudget;
    const jobCpu = this.#ctx.ledger.close(op.job, charged);
    const record: OperationRecord = Object.freeze({
      job: op.job,
      attempt: op.attempt,
      status,
      kill,
      phase: op.phase,
      cpuMicros: cpu,
      jobCpuMicros: jobCpu,
      cpuBudgetMicros: op.cpuBudget,
      elapsedBudgetMs: op.elapsedBudget,
      elapsedMs: Math.max(0, this.#ctx.clock.now() - op.startedAt),
      cancelAckMs: op.cancelAckMs,
      result,
      memoryPeakSampledBytes: op.memoryPeak,
      memorySampleCount: op.memorySampleCount,
      heapReportedBytes: op.heap,
      ...(op.diagnostics
        ? {
            memoryPeakAtBeginBytes: op.peakAtBegin,
            memoryPeakAtEndBytes: peakAtEnd,
            pageFaults: counterDelta(op.faultsAtBegin?.faults, faultsAtEnd?.faults),
            majorPageFaults: counterDelta(op.faultsAtBegin?.majorFaults, faultsAtEnd?.majorFaults),
          }
        : {}),
    });
    this.#statuses[status] = Math.min(Number.MAX_SAFE_INTEGER, this.#statuses[status] + 1);
    this.#last = record;
    op.resolve(record);
  }

  /**
   * The boundary readings of an operation. A failed read is unavailable, never a guess. A peak
   * reading also refreshes the lifetime peak of the record.
   */
  async #readBoundary(diagnostics: boolean): Promise<BoundaryReading> {
    let r: BoundaryReading;
    try {
      // An ordinary operation reads only the CPU counter: no diagnostic read can delay it.
      r = diagnostics
        ? await this.#run.readBoundary()
        : { cpuMicros: await this.#run.readCpu(), memoryPeakBytes: null, faults: null };
    } catch {
      return { cpuMicros: null, memoryPeakBytes: null, faults: null };
    }
    if (r.memoryPeakBytes !== null)
      this.#memoryPeak = Math.max(this.#memoryPeak ?? 0, r.memoryPeakBytes);
    return r;
  }

  /** The token of a `memory.current` reading that starts now: the current operation, or 0. */
  #memoryStart(): number {
    const op = this.#op;
    // A reading after the worker reported the end belongs to no operation.
    this.#memoryStarts = Math.min(Number.MAX_SAFE_INTEGER, this.#memoryStarts + 1);
    this.#memoryInFlight = this.#memoryStarts;
    if (op === null || op.ending || op.sampling) return 0;
    op.sampling = true;
    return op.seq;
  }

  /**
   * A `memory.current` reading arrived. The worker values take a credible value: a running worker
   * group always holds memory, so a zero is a failed reading there, as an unreadable value is.
   * `memory.peak` only rises: a late reading never replaces a newer, higher peak. The operation of
   * the token takes the reading only while that operation has not settled.
   */
  #memoryEnd(token: number, current: number | null, peak: number | null): void {
    const credible = current !== null && current > 0;
    const from = this.#memoryInFlight;
    this.#memoryInFlight = null;
    if (this.#state !== 'stopping' && this.#state !== 'ended') {
      if (credible) {
        this.#memory = current;
        this.#memorySamples = Math.min(Number.MAX_SAFE_INTEGER, this.#memorySamples + 1);
        this.#memoryFrom = from;
      }
      if (peak !== null) this.#memoryPeak = Math.max(this.#memoryPeak ?? 0, peak);
    }
    const op = this.#op;
    if (token === 0 || op === null || op.seq !== token || !op.sampling) return;
    op.sampling = false;
    if (!credible) op.memorySampleCount = null;
    else {
      if (op.memorySampleCount !== null) op.memorySampleCount += 1;
      op.memoryPeak = Math.max(op.memoryPeak ?? 0, current);
    }
  }

  /** A tick took no memory reading: missed for the operation that is current now. */
  #memoryMissed(): void {
    const op = this.#op;
    if (op !== null && !op.ending) op.memorySampleCount = null;
  }

  /** A `pids.events` count arrived. The count only rises: a late reading never lowers it. */
  #pidsEnd(count: number | null): void {
    if (count !== null) this.#pidsMaxEvents = Math.max(this.#pidsMaxEvents ?? 0, count);
  }

  #tick(r: TickReadings): TickAction {
    if (this.#state === 'stopping' || this.#state === 'ended') return null;
    const action = this.#decide(r);
    // Every action ends the worker: no operation may begin after it.
    if (action !== null) this.#state = 'stopping';
    return action;
  }

  #decide(r: TickReadings): TickAction {
    if (r.cpuMicros !== null) this.#residentCpu = r.cpuMicros;
    // Memory readings arrive through `#memoryEnd`, tied to the operation of their start.
    const b = this.#ctx.budgets;
    const released = this.#run.releasedAt ?? r.now;
    const lifetime = r.now - released;

    if (this.#state === 'launching') {
      // Released, but the payload has not taken operations within the launch budget.
      return lifetime >= b.launchMs ? { kill: 'launch-timeout' } : null;
    }
    const busy = this.#op !== null || this.#beginning;
    const op = this.#op;
    if (op !== null) {
      if (r.cpuMicros !== null) op.cpu = Math.max(0, r.cpuMicros - op.baseline);
      if (op.cpu !== null && op.cpu >= op.cpuBudget) return { kill: 'cpu-budget' };
      if (r.now - op.startedAt >= op.elapsedBudget) return { kill: 'elapsed-budget' };
    }
    // A cancellation without its acknowledgement in time means a stalled worker, busy or not.
    const head = this.#cancels[0];
    if (head !== undefined && r.now >= head.deadline) return { kill: 'cancel-timeout' };

    const ceiling = this.#ceiling(r.cpuMicros, lifetime);
    if (ceiling !== null) return busy ? { kill: ceiling } : { shutdown: ceiling };
    this.#recycle = this.#advice(r.cpuMicros, lifetime);
    if (
      !busy &&
      this.#state === 'idle' &&
      this.#idleSince !== null &&
      r.now - this.#idleSince >= b.residentIdleMs
    ) {
      return { shutdown: 'idle-expired' };
    }
    return null;
  }

  #ceiling(cpu: number | null, lifetime: number): RecycleReason | null {
    const b = this.#ctx.budgets;
    if (cpu !== null && cpu >= b.residentCpuMicros) return 'resident-cpu';
    if (lifetime >= b.residentLifetimeMs) return 'resident-lifetime';
    return null;
  }

  #advice(cpu: number | null, lifetime: number): RecycleReason | null {
    const b = this.#ctx.budgets;
    const near = (value: number, ceiling: number): boolean =>
      value * 100 >= ceiling * RECYCLE_ADVICE_PERCENT;
    if (this.#recycle !== null) return this.#recycle;
    if (cpu !== null && near(cpu, b.residentCpuMicros)) return 'resident-cpu';
    if (near(lifetime, b.residentLifetimeMs)) return 'resident-lifetime';
    return null;
  }

  #ended(
    attribution: ExitAttribution | null,
    refusal: RefusalCode | null,
    usage: GroupUsage | null
  ): void {
    this.#attribution = attribution;
    this.#refusal = refusal;
    if (this.#state !== 'ended') this.#state = 'stopping';
    if (usage !== null) {
      if (usage.cpuUsageMicros !== null) this.#residentCpu = usage.cpuUsageMicros;
      if (usage.memoryPeakBytes !== null)
        this.#memoryPeak = Math.max(this.#memoryPeak ?? 0, usage.memoryPeakBytes);
      if (usage.pidsMaxEvents !== null)
        this.#pidsMaxEvents = Math.max(this.#pidsMaxEvents ?? 0, usage.pidsMaxEvents);
    }
    if (this.#proof === null) {
      this.#resolveReady(err(refusal ?? 'gate-not-ready'));
    }
    this.#proof = null;
    if (typeof __XLSX_TEST_METER__ !== 'undefined' && __XLSX_TEST_METER__ === true)
      this.#run.meterEnd();
    const op = this.#op;
    if (op !== null) {
      const end = usage?.cpuUsageMicros ?? null;
      const cpu = end === null ? null : Math.max(0, end - op.baseline);
      const kill = this.#run.record.kill;
      // No `memory.stat` read at exit: the fault counts of a lost operation are unavailable.
      const peak = usage?.memoryPeakBytes ?? null;
      this.#settle(op, operationStatus(attribution, kill), kill, cpu, null, peak, null);
    }
    this.#cancels = [];
  }
}

/**
 * The growth of a cumulative counter between two readings, or `null` when either reading is
 * missing or the counter went down: a counter that goes down was not one group over one window.
 */
function counterDelta(begin: number | undefined, end: number | undefined): number | null {
  if (begin === undefined || end === undefined || end < begin) return null;
  return end - begin;
}

/** How an operation ends when its worker ended first. Supervisor evidence only. */
function operationStatus(
  attribution: ExitAttribution | null,
  kill: KillReason | null
): OperationStatus {
  if (attribution === 'memory-limit') return 'memory-limit';
  switch (kill) {
    case 'cpu-budget':
    case 'elapsed-budget':
    case 'cancel-timeout':
      return 'budget-exceeded';
    case 'closed':
    case 'idle-expired':
    case 'resident-cpu':
    case 'resident-lifetime':
      return 'interrupted';
    default:
      return 'worker-lost';
  }
}
