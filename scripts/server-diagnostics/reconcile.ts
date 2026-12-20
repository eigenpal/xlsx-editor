// The causal check of a collected worker boundary trace
// (`openspec/changes/server-workbook-calculation/diagnostics.md`, "Correlation without
// authority" and "Explain invalidation and memory"; tasks 1.3 and 8.1). Test-side only.
//
// The checks:
// - Loss: a dropped, refused or unclocked record, a sequence gap or a full namespace makes the
//   evidence incomplete. Missing evidence is never read as zero.
// - Handoffs: every receive has one earlier send of the same handoff, and every send has one
//   receive. A send is excused only when the supervisor recorded the loss of the receiving worker
//   after it. Each event names only earlier causes that the trace holds.
// - Clocks: queue entry and exit of one attempt are on the same clock. A wait is never computed
//   across two clocks.
// - Supersession and retry: a superseded job links to its replacement, which starts later. A
//   retry links to the end of an earlier attempt of the same job and uses a new attempt. CPU
//   already spent on a superseded or failed attempt stays charged as discarded CPU.
// - CPU: an attempt's CPU comes from external group readings only, never decreases, and the job
//   CPU that admission charged at the end equals the sum of the attempts so far.
// - Causes: a `memory-limit` exit needs an external memory limit event of the same worker before
//   it. A limit end cause needs an external limit event of a worker of the job anywhere in the
//   trace, because the supervisor emits the job end before the worker retirement that carries the
//   reading. A worker record never proves a cause. A lost worker proves no cause.
// - Operations: every operation begin has one end, and every end has one earlier begin. A
//   preemption stops a job that started.
// - Memory: only external readings count. A worker's sampled operation peak never exceeds the
//   process-group high-water mark read at its retirement. With a proven memory limit as an
//   option, a high-water mark above it is a containment failure. A retired worker without a
//   high-water mark is counted as unavailable, never as zero.
// - Elapsed time: an operation without its record has no elapsed time. It is counted as
//   unavailable.
// - Worker operations: a worker record names an operation that the supervisor began, in the
//   order start, work, one end. The end that the worker saw matches the supervisor's end of a
//   completed, refused, failed or cancelled operation. A killed or lost operation is a valid
//   end, but its worker could not deliver an end: when the worker started it, the trace is
//   interrupted (`worker-interrupted`, counted in `workerInterrupted`), never complete. A worker
//   start of an operation that the supervisor never started contradicts it. The worker elapsed
//   time is the end minus the start on that worker's own clock, inside one operation: measured
//   (0 is a value), or unavailable when a record is missing, unclocked or dropped. A dropped
//   worker record makes the evidence incomplete.
// - Worker evidence: when the trace holds worker records, a started job without one is a finding.
//   A supervisor-only trace marks every job's worker evidence unavailable, never measured. A job
//   with an interrupted, unended or dropped worker operation has unavailable worker evidence,
//   never measured.
// - Phase: the last confirmed phase of each job comes from supervisor-side records, so it
//   survives the loss of every worker record. With owner evidence, the owner's job record gives
//   the phase and attempt.
// - Joins: a worker record names the worker and attempt of the operation that the supervisor
//   began, when it names them. An operation ends on the worker that began it.
// - Sums: a cumulative count saturates at the largest safe integer, and an overflow makes the
//   evidence incomplete (`count-overflow`), never a wrong total.
// - Owner evidence (`ReconcileOptions.owner`, given by the bridge of a supervisor run): each owner
//   counter that moves with exactly one record equals the traced count of that record, and no
//   owner reports an undelivered event. A job operation begins only on a worker whose ready record the trace holds. Each
//   owner job record matches the traced job: its end cause, its attempt, and a traced phase if
//   one exists. A traced ended job without an owner record is missing evidence while the owner
//   list was not full. An unreadable owner count is a finding, never a pass.
// - Opens (`open-work.ts`): each `workbook-open` has its complete block of `open-work` counts
//   right after it, and the counts agree with the open reply rules and with `temporaryBytes`.

import {
  DIAGNOSTIC_LIMITS,
  EXTERNAL_AUTHORS,
  type AttemptSource,
  type Availability,
  type EventKind,
  type FindingCode,
} from './catalog.ts';
import { checkOpens } from './open-work.ts';
import { writerWork } from './writer-audit.ts';
import { WRITER_KINDS, checkWriter, type WriterTotals } from './writer-trace.ts';
import type { Collected, DiagnosticEvent } from './recorder.ts';

export interface Finding {
  readonly code: FindingCode;
  /** The sequence number of the first record involved, or null for the trace as a whole. */
  readonly seq: number | null;
}

/** What the trace proves about one job, by run-local ordinal. */
export interface JobSummary {
  readonly job: number;
  readonly attempts: number;
  /** The last phase that a supervisor-side record confirmed, or null when none did. */
  readonly lastPhase: string | null;
  /**
   * The attempt whose phase `lastPhase` is. From an owner record (`lastAttemptSource` `owner`):
   * the owner's verified attempt number of the job input, 1 for the first try. A retry is a new
   * job, so this number is not a position in this job's trace. From the trace alone (`trace`):
   * the position, from 1, of the attempt in this job's records. Null when no phase is known.
   */
  readonly lastAttempt: number | null;
  readonly lastAttemptSource: AttemptSource | null;
  /** The end cause that admission recorded, or null while the job is open. */
  readonly end: string | null;
  /** The cause that external evidence proves. `worker-lost` when nothing proves one. */
  readonly provenExit: string | null;
  readonly cpuUsefulMicros: number | null;
  readonly cpuDiscardedMicros: number | null;
  readonly supersededBy: number | null;
  /** Whether any worker-authored record of this job survived. */
  readonly workerEvidence: Availability;
}

export interface Reconciliation {
  readonly complete: boolean;
  readonly findings: readonly Finding[];
  /** Findings past the cap, counted only. */
  readonly moreFindings: number;
  readonly jobs: readonly JobSummary[];
  readonly moreJobs: number;
  readonly totals: {
    readonly cpuUsefulMicros: number | null;
    readonly cpuDiscardedMicros: number | null;
    readonly handoffs: number;
    readonly lostEvents: number;
    /** The worker-authored records. Zero: the worker side is unavailable, not measured empty. */
    readonly workerRecords: number;
    /** The highest external process-group high-water mark, or null when no worker had one. */
    readonly memoryPeakMaxBytes: number | null;
    /** Retired workers without an external high-water mark. */
    readonly peaksUnavailable: number;
    /** Operations without an elapsed time. */
    readonly elapsedUnavailable: number;
    /** Worker-side operations: started, with a measured or unavailable elapsed time. */
    readonly workerOperations: number;
    readonly workerElapsedMeasured: number;
    readonly workerElapsedUnavailable: number;
    /** Worker operations that started and that a killed or lost operation interrupted. */
    readonly workerInterrupted: number;
    /** The longest measured worker elapsed time, or null when none was measured. */
    readonly workerElapsedMaxMs: number | null;
    /** The work units that the worker reported, a claim to check against an oracle. */
    readonly workerWorkUnits: number;
    /** Opens whose work counts the trace holds complete and in agreement (`open-work.ts`). */
    readonly opens: number;
    /** The writer records and their source (`writer-trace.ts`). */
    readonly writer: WriterTotals;
    readonly writerWork: ReturnType<typeof writerWork>;
  };
}

export interface ReconcileOptions {
  /**
   * The memory limit that the isolation proof verified for each worker group, in bytes. When set,
   * an external high-water mark above it is a `memory-over-limit` finding. Leave it unset when no
   * proof was checked: the check is then not made, never passed.
   */
  readonly memoryLimitBytes?: number;
  /**
   * Worker images that the reader refused whole, and records that the worker meter dropped
   * without a `dropped` record in the trace (a trace record is found on its own).
   */
  readonly workerImagesRefused?: number;
  readonly workerDropped?: number;
  /** A count of the reader that saturated: the evidence is incomplete. */
  readonly countOverflow?: boolean;
  /** The owner evidence of a supervisor run. Leave it unset for a trace without an owner. */
  readonly owner?: OwnerEvidence;
}

/** One owner job record, with its job and attempt as run-local ordinals (null: not traced). */
export interface OwnerJob {
  readonly job: number | null;
  /** The earlier job that this one retries: undefined when the owner names none. */
  readonly retryOf?: number | null;
  readonly attempt: number | null;
  /** The owner's verified attempt number, from 1: a bounded count, never an identity. */
  readonly attemptNumber: number;
  readonly phase: string;
  readonly cause: string;
}

/**
 * One owner counter that moves with exactly one traced record: the records of `kind` (and of
 * `code`, when given) must number `count`. Null: unreadable, never zero.
 */
export interface OwnerCount {
  readonly kind: EventKind;
  readonly code: string | null;
  readonly count: number | null;
}

/** The counts and job records that the owners keep. */
export interface OwnerEvidence {
  readonly counts: readonly OwnerCount[];
  /** Events that an owner counted as not delivered to its sink. Null: unreadable. */
  readonly undelivered: number | null;
  /** Null: unreadable. */
  readonly jobs: readonly OwnerJob[] | null;
  /** The workers that the supervisor created, and those still resident. Null: unreadable. */
  readonly launched: number | null;
  readonly residents: number | null;
  /** The owner list was full, so it may have dropped its oldest records. */
  readonly jobsFull: boolean;
}

const SAFE = Number.MAX_SAFE_INTEGER;

interface AttemptState {
  started: boolean;
  worker: number | null;
  cpu: number | null;
  ended: string | null;
  queueEnter: DiagnosticEvent | null;
}

interface JobState {
  readonly job: number;
  readonly attempts: Map<number, AttemptState>;
  order: number[];
  end: string | null;
  endValue: number | null;
  lastPhase: string | null;
  lastAttempt: number | null;
  /** The owner's verified attempt number, once an owner record joined this job. */
  ownerAttempt: number | null;
  supersededBy: number | null;
  startSeq: number | null;
  workers: Set<number>;
  workerRecords: number;
  /** A worker operation of this job was interrupted, lacks its end or lost records. */
  workerPartial: boolean;
}

/**
 * The exits after which the worker delivered its last record in order. After any other exit (a
 * lost worker, a limit, a kill) a send of that worker can stay without a receive.
 */
const ORDERLY_EXITS: ReadonlySet<string> = new Set(['completed', 'failed', 'cancelled']);

/** The end causes that a limit event must prove, with the limit that proves each. */
const PROVEN_BY: Readonly<Record<string, string>> = {
  'memory-limit': 'memory',
  'cpu-limit': 'cpu',
  'pids-limit': 'pids',
};

const external = (e: DiagnosticEvent): boolean => EXTERNAL_AUTHORS.includes(e.author);

/** The CPU of an attempt: its last external reading, zero if it never started, else unknown. */
const attemptCpu = (a: AttemptState): number | null => a.cpu ?? (a.started ? null : 0);

export function reconcile(trace: Collected, options: ReconcileOptions = {}): Reconciliation {
  const memoryLimit = options.memoryLimitBytes;
  if (memoryLimit !== undefined && !(Number.isSafeInteger(memoryLimit) && memoryLimit > 0))
    throw new TypeError('memoryLimitBytes must be a positive safe integer');
  const findings: Finding[] = [];
  let moreFindings = 0;
  const find = (code: FindingCode, seq: number | null): void => {
    if (findings.length < DIAGNOSTIC_LIMITS.findings) findings.push(Object.freeze({ code, seq }));
    else moreFindings += 1;
  };

  // Loss.
  if (trace.loss.events > 0) find('events-lost', null);
  if (trace.loss.refused > 0) find('records-refused', null);
  if (trace.loss.unclocked > 0) find('clock-regression', null);
  if (trace.namespaceFull > 0) find('namespace-full', null);
  const bySeq = new Map<number, DiagnosticEvent>();
  for (const e of trace.events) bySeq.set(e.seq, e);
  if (trace.loss.events === 0 && bySeq.size !== trace.next) {
    for (let s = 0; s < trace.next; s += 1)
      if (!bySeq.has(s)) {
        find('sequence-gap', s);
        break;
      }
  }
  const events = [...trace.events].sort((a, b) => a.seq - b.seq);
  for (const e of events)
    for (const c of e.causes)
      if (!bySeq.has(c)) {
        find('unknown-cause', e.seq);
        break;
      }

  // Supervisor operations, by ordinal: the first begin (job null for maintenance) and the end.
  const opBegin = new Map<number, DiagnosticEvent>();
  const opEnd = new Map<number, { code: string; seq: number }>();
  for (const e of events)
    if (e.kind === 'operation-begin' && !opBegin.has(e.operation!)) opBegin.set(e.operation!, e);
    else if (e.kind === 'operation-end' && !opEnd.has(e.operation!)) {
      opEnd.set(e.operation!, { code: e.code!, seq: e.seq });
      // A runner publishes the begin only after its worker accepts the operation.
      if (e.code === 'not-started' && opBegin.has(e.operation!)) find('worker-end-mismatch', e.seq);
      // An operation ends on the worker that began it.
      const begin = opBegin.get(e.operation!);
      if (begin !== undefined && begin.worker !== e.worker)
        find('operation-worker-mismatch', e.seq);
    }
  // A cumulative count saturates. An overflow is a finding, so a total is never wrong.
  let overflowed = options.countOverflow === true;
  const add = (a: number, b: number): number => {
    if (a > SAFE - b) {
      overflowed = true;
      return SAFE;
    }
    return a + b;
  };
  if ((options.workerImagesRefused ?? 0) > 0) find('worker-image-refused', null);
  if ((options.workerDropped ?? 0) > 0) find('worker-records-dropped', null);

  // Workers stopped abruptly, by worker ordinal, as the supervisor saw them.
  const lostAt = new Map<number, number>();
  for (const e of events)
    if (
      external(e) &&
      e.worker !== null &&
      e.kind === 'exit' &&
      !ORDERLY_EXITS.has(e.code!) &&
      !lostAt.has(e.worker)
    )
      lostAt.set(e.worker, e.seq);

  // Handoffs.
  const sends = new Map<number, DiagnosticEvent>();
  const receives = new Map<number, DiagnosticEvent>();
  for (const e of events) {
    if (e.kind !== 'send' && e.kind !== 'receive') continue;
    const map = e.kind === 'send' ? sends : receives;
    if (map.has(e.handoff!)) find('duplicate-handoff', e.seq);
    else map.set(e.handoff!, e);
  }
  for (const [h, r] of receives) {
    const s = sends.get(h);
    if (s === undefined || s.seq > r.seq) find('unpaired-receive', r.seq);
  }
  for (const [h, s] of sends) {
    if (receives.has(h)) continue;
    // Only a supervisor record of an abrupt exit of the worker, after the send, excuses it.
    const excused = s.worker !== null && (lostAt.get(s.worker) ?? -1) > s.seq;
    if (!excused) find('unpaired-send', s.seq);
  }

  // Jobs and attempts.
  const jobs = new Map<number, JobState>();
  const jobOf = (job: number): JobState => {
    let j = jobs.get(job);
    if (j === undefined) {
      j = {
        job,
        attempts: new Map(),
        order: [],
        end: null,
        endValue: null,
        lastPhase: null,
        lastAttempt: null,
        ownerAttempt: null,
        supersededBy: null,
        startSeq: null,
        workers: new Set(),
        workerRecords: 0,
        workerPartial: false,
      };
      jobs.set(job, j);
    }
    return j;
  };
  const attemptOf = (j: JobState, attempt: number): AttemptState => {
    let a = j.attempts.get(attempt);
    if (a === undefined) {
      a = { started: false, worker: null, cpu: null, ended: null, queueEnter: null };
      j.attempts.set(attempt, a);
      j.order.push(attempt);
    }
    return a;
  };
  // Limit events by worker, as sequence numbers of external readings.
  const limits = new Map<number, { code: string; seq: number }[]>();
  const openOps = new Map<number, number>();
  // External memory readings by worker: the sampled operation peaks and the retirement peak.
  const sampledPeak = new Map<number, { bytes: number; seq: number }>();
  const groupPeak = new Map<number, { bytes: number; seq: number }>();
  const retired = new Set<number>();
  let elapsedUnavailable = 0;
  const workerOps = new Map<
    number,
    {
      start: DiagnosticEvent | null;
      end: DiagnosticEvent | null;
      dropped: number;
      unknown: boolean;
      mismatch: boolean;
    }
  >();
  const ready = new Set<number>();
  const owner = options.owner;
  let workerWorkUnits = 0;
  const limitEnds: { j: JobState; e: DiagnosticEvent; limit: string }[] = [];
  /** Ends a job, and its attempt when it names one. */
  const endJob = (j: JobState, a: AttemptState | null, e: DiagnosticEvent): void => {
    if ((a !== null && a.ended !== null) || j.end !== null) find('job-ended-twice', e.seq);
    if (a !== null) a.ended = e.code;
    j.end = e.code;
    j.endValue = e.value;
    const limit = PROVEN_BY[e.code!];
    if (limit !== undefined) limitEnds.push({ j, e, limit });
    // The CPU that admission charged for the job equals the sum of its attempts. An attempt that
    // never started spent no CPU. One that started needs a reading. A null charge is
    // unavailable: a supervisor job end carries none.
    if (e.value === null) return;
    const spent = j.order.map((n) => attemptCpu(j.attempts.get(n)!));
    if (spent.some((c) => c === null)) find('cpu-unmeasured', e.seq);
    else if (spent.reduce((sum, c) => sum! + c!, 0) !== e.value) find('budget-mismatch', e.seq);
  };

  for (const e of events) {
    if (e.kind === 'limit-event') {
      if (!external(e)) find('self-reported-cause', e.seq);
      else {
        const list = limits.get(e.worker!) ?? [];
        list.push({ code: e.code!, seq: e.seq });
        limits.set(e.worker!, list);
      }
      continue;
    }
    if (e.kind === 'exit') {
      if (!external(e)) find('self-reported-cause', e.seq);
      else if (e.code === 'memory-limit') {
        const proof = (limits.get(e.worker!) ?? []).some((l) => l.code === 'memory');
        if (!proof) find('unproven-limit', e.seq);
      }
      continue;
    }
    if (e.kind === 'memory-sampled' || e.kind === 'memory-peak') {
      // A worker record of its own memory is a claim: it proves nothing.
      if (!external(e)) continue;
      const map = e.kind === 'memory-sampled' ? sampledPeak : groupPeak;
      const seen = map.get(e.worker!);
      if (seen === undefined || e.value! > seen.bytes)
        map.set(e.worker!, { bytes: e.value!, seq: e.seq });
      continue;
    }
    if (e.kind === 'worker-op') {
      const op = e.operation!;
      let w = workerOps.get(op);
      const begin = opBegin.get(op);
      if (w === undefined) {
        w = { start: null, end: null, dropped: 0, unknown: begin === undefined, mismatch: false };
        if (w.unknown) find('worker-op-unknown', e.seq);
        workerOps.set(op, w);
      }
      // Each record names the worker and attempt of the operation, when both sides name them.
      if (
        begin !== undefined &&
        !w.mismatch &&
        ((e.worker !== null && begin.worker !== null && e.worker !== begin.worker) ||
          (e.attempt !== null && begin.attempt !== null && e.attempt !== begin.attempt))
      ) {
        w.mismatch = true;
        find('worker-op-mismatch', e.seq);
      }
      // The worker record counts as worker evidence of the job of its operation.
      const job = begin?.job;
      if (job !== undefined && job !== null) jobOf(job).workerRecords += 1;
      if (e.code === 'dropped') w.dropped = add(w.dropped, e.value ?? 0);
      else if (e.code === 'start') {
        if (w.start !== null) find('worker-op-order', e.seq);
        else w.start = e;
      } else if (w.start === null || w.end !== null) find('worker-op-order', e.seq);
      else if (e.code === 'work') workerWorkUnits = add(workerWorkUnits, e.value ?? 0);
      else w.end = e;
      continue;
    }
    if (e.kind === 'retire') retired.add(e.worker!);
    if (e.kind === 'worker-ready') ready.add(e.worker!);
    // A job operation needs a worker that the supervisor made ready (after its isolation proof).
    // Maintenance operations, such as a restore, run before that.
    if (
      owner !== undefined &&
      e.kind === 'operation-begin' &&
      e.job !== null &&
      !ready.has(e.worker!)
    )
      find('worker-unready', e.seq);
    if (e.kind === 'elapsed' && e.value === null) elapsedUnavailable += 1;
    // Operations pair by their ordinal, with or without a job.
    if (e.kind === 'operation-begin') {
      if (openOps.has(e.operation!)) find('operation-unpaired', e.seq);
      openOps.set(e.operation!, e.seq);
    } else if (e.kind === 'operation-end' && !openOps.delete(e.operation!)) {
      find('operation-unpaired', e.seq);
    }
    if (e.job === null) continue;
    const j = jobOf(e.job);
    if (e.author === 'worker') j.workerRecords += 1;
    if (e.worker !== null) j.workers.add(e.worker);
    if (e.attempt === null) {
      if (e.kind === 'supersede') j.supersededBy = e.related;
      else if (e.kind === 'preempt' && j.startSeq === null) find('preempt-unstarted', e.seq);
      // A supervisor job end names no attempt: it ends the last attempt, if one exists.
      else if (e.kind === 'end') {
        const last = j.order.at(-1);
        endJob(j, last === undefined ? null : j.attempts.get(last)!, e);
      }
      continue;
    }
    const known = j.attempts.has(e.attempt);
    if (e.kind === 'retry') {
      // A retry uses a new attempt and links to the end of an earlier attempt of the same job.
      if (known) find('retry-reused-attempt', e.seq);
      const linked = e.causes.some((c) => {
        const cause = bySeq.get(c);
        return cause?.kind === 'end' && cause.job === e.job && cause.attempt !== e.attempt;
      });
      if (!linked) find('retry-unlinked', e.seq);
      // A retry reopens the job: it ends again later.
      j.end = null;
    }
    const a = attemptOf(j, e.attempt);
    switch (e.kind) {
      case 'queue-enter':
        a.queueEnter = e;
        break;
      case 'queue-exit':
        if (a.queueEnter === null) find('queue-unpaired', e.seq);
        // Each worker has its own clock: the same clock name on two workers is two clocks.
        else if (
          a.queueEnter.clock !== e.clock ||
          (e.clock === 'worker' && a.queueEnter.worker !== e.worker)
        )
          find('queue-cross-clock', e.seq);
        break;
      case 'start':
      case 'operation-begin':
        a.started = true;
        a.worker = e.worker;
        if (j.startSeq === null) j.startSeq = e.seq;
        break;
      case 'phase':
        if (external(e)) {
          j.lastPhase = e.code;
          j.lastAttempt = e.attempt;
        }
        break;
      case 'cpu':
        // CPU comes from the group reading outside the worker.
        if (!external(e)) find('self-reported-cause', e.seq);
        else {
          if (a.cpu !== null && e.value! < a.cpu) find('cpu-regression', e.seq);
          a.cpu = Math.max(a.cpu ?? 0, e.value!);
        }
        break;
      case 'end':
        endJob(j, a, e);
        break;
      default:
        break;
    }
  }

  for (const seq of openOps.values()) find('operation-unpaired', seq);
  // A limit cause needs an external limit event of a worker of the job. The supervisor emits the
  // job end before the worker retirement that carries the reading, so the reading may come later.
  for (const { j, e, limit } of limitEnds) {
    const proof = [...j.workers].some((w) => (limits.get(w) ?? []).some((l) => l.code === limit));
    if (!proof) find('unproven-limit', e.seq);
  }

  // Worker operations against the supervisor's operations.
  const WORKER_END: Readonly<Record<string, string>> = {
    completed: 'complete',
    refused: 'refused',
    failed: 'fail',
    cancelled: 'cancel',
  };
  let workerElapsedMeasured = 0;
  let workerElapsedUnavailable = 0;
  let workerInterrupted = 0;
  let workerElapsedMax: number | null = null;
  /** Marks the worker evidence of the job of `op` partial. */
  const partial = (op: number): void => {
    const job = opBegin.get(op)?.job;
    if (job !== undefined && job !== null) jobOf(job).workerPartial = true;
  };
  if (workerOps.size > 0) {
    for (const [op, end] of opEnd) {
      const expected = WORKER_END[end.code];
      if (expected === undefined) continue;
      const w = workerOps.get(op);
      if (w?.end === undefined || w.end === null) {
        // A dropped record explains a missing end, and is a finding of its own.
        if ((w?.dropped ?? 0) === 0) find('worker-end-missing', end.seq);
      } else if (w.end.code !== expected) {
        // A cancellation at delivery takes precedence over a completed or refused
        // reply (OperationRunner.#run). The payload still measured its own decision.
        const lateCancel =
          expected === 'cancel' && (w.end.code === 'complete' || w.end.code === 'refused');
        if (!lateCancel) {
          find('worker-end-mismatch', w.end.seq);
          partial(op);
        }
      }
    }
    for (const [op, w] of workerOps) {
      if (w.dropped > 0) {
        find('worker-records-dropped', w.start?.seq ?? null);
        partial(op);
      }
      if (w.start === null) continue;
      const end = opEnd.get(op);
      if (end?.code === 'not-started') {
        if (!opBegin.has(op)) find('worker-end-mismatch', w.start.seq);
        partial(op);
        workerElapsedUnavailable += 1;
        continue;
      }
      if (w.end === null) {
        if (end !== undefined && WORKER_END[end.code] !== undefined) partial(op);
        else if (end !== undefined && w.dropped === 0) {
          // A killed or lost operation: a valid end, and an interrupted worker trace.
          find('worker-interrupted', w.start.seq);
          workerInterrupted += 1;
          partial(op);
        }
      }
      const s0 = w.start;
      const s1 = w.end;
      // One worker, one operation, one clock: the only subtraction of worker times.
      if (
        s1 !== null &&
        w.dropped === 0 &&
        s0.at !== null &&
        s1.at !== null &&
        s0.worker === s1.worker
      ) {
        workerElapsedMeasured += 1;
        workerElapsedMax = Math.max(workerElapsedMax ?? 0, s1.at - s0.at);
      } else workerElapsedUnavailable += 1;
    }
  }

  const opens = checkOpens(events, find);
  const writer = checkWriter(events, find);
  if (owner !== undefined) joinOwner(owner, events, jobs, attemptOf, find);
  if (overflowed) find('count-overflow', null);

  // Memory: a sampled peak above the high-water mark contradicts the external evidence.
  for (const [worker, sampled] of sampledPeak) {
    const peak = groupPeak.get(worker);
    if (peak !== undefined && sampled.bytes > peak.bytes)
      find('memory-sample-above-peak', sampled.seq);
  }
  if (memoryLimit !== undefined)
    for (const peak of groupPeak.values())
      if (peak.bytes > memoryLimit) find('memory-over-limit', peak.seq);
  let peaksUnavailable = 0;
  for (const worker of retired) if (!groupPeak.has(worker)) peaksUnavailable += 1;
  let memoryPeakMax: number | null = null;
  for (const peak of groupPeak.values()) memoryPeakMax = Math.max(memoryPeakMax ?? 0, peak.bytes);

  // Supersession: the replacement must start after the record that names it.
  for (const e of events)
    if (e.kind === 'supersede') {
      const replacement = jobs.get(e.related!);
      if (
        replacement === undefined ||
        replacement.startSeq === null ||
        replacement.startSeq < e.seq
      )
        find('supersede-unlinked', e.seq);
    }

  // Summaries.
  const workerRecords = events.filter((e) => e.author === 'worker').length;
  const summaries: JobSummary[] = [];
  let moreJobs = 0;
  let useful: number | null = 0;
  let discarded: number | null = 0;
  const sorted = [...jobs.values()].sort((a, b) => a.job - b.job);
  for (const j of sorted) {
    if (j.startSeq !== null && j.end === null) find('job-unterminated', j.startSeq);
    // Useful CPU is the CPU of the last attempt of a completed job that nothing superseded.
    // Every other attempt's CPU stays charged as discarded.
    let jobUseful: number | null = 0;
    let jobDiscarded: number | null = 0;
    j.order.forEach((n, i) => {
      const a = j.attempts.get(n)!;
      const cpu = attemptCpu(a);
      const completed =
        i === j.order.length - 1 && a.ended === 'completed' && j.supersededBy === null;
      if (completed) jobUseful = cpu === null || jobUseful === null ? null : jobUseful + cpu;
      else jobDiscarded = cpu === null || jobDiscarded === null ? null : jobDiscarded + cpu;
    });
    useful = useful === null || jobUseful === null ? null : useful + jobUseful;
    discarded = discarded === null || jobDiscarded === null ? null : discarded + jobDiscarded;
    // The exit of the job is the proven exit of the worker of its last started attempt.
    const lastStarted = [...j.order].reverse().find((n) => j.attempts.get(n)!.started);
    const lastWorker = lastStarted === undefined ? null : j.attempts.get(lastStarted)!.worker;
    const provenExitCode = lastWorker === null ? null : provenExit(events, lastWorker);
    const workerEvidence: Availability =
      j.workerRecords > 0 && !j.workerPartial ? 'measured' : 'unavailable';
    // When the worker writes records, a started job without one lost them. A trace with no worker
    // record at all (a supervisor-only trace) marks every job unavailable without a finding. A
    // partial job has a finding of its own.
    if (j.workerRecords === 0 && j.startSeq !== null && workerRecords > 0)
      find('worker-evidence-unavailable', j.startSeq);
    if (summaries.length >= DIAGNOSTIC_LIMITS.jobs) {
      moreJobs += 1;
      continue;
    }
    summaries.push(
      Object.freeze({
        job: j.job,
        attempts: j.order.length,
        lastPhase: j.lastPhase,
        lastAttempt:
          j.ownerAttempt !== null
            ? j.ownerAttempt
            : j.lastAttempt === null
              ? null
              : j.order.indexOf(j.lastAttempt) + 1,
        lastAttemptSource:
          j.ownerAttempt !== null ? 'owner' : j.lastAttempt === null ? null : 'trace',
        end: j.end,
        provenExit: provenExitCode,
        cpuUsefulMicros: jobUseful,
        cpuDiscardedMicros: jobDiscarded,
        supersededBy: j.supersededBy,
        workerEvidence,
      })
    );
  }
  for (const e of events)
    if (e.kind === 'coalesce' && e.code === 'incomplete') find('attribution-overflow', e.seq);
  if (moreFindings > 0) find('findings-truncated', null);

  return Object.freeze({
    complete: findings.length === 0 && moreFindings === 0,
    findings: Object.freeze(findings),
    moreFindings,
    jobs: Object.freeze(summaries),
    moreJobs,
    totals: Object.freeze({
      cpuUsefulMicros: useful,
      cpuDiscardedMicros: discarded,
      handoffs: sends.size,
      lostEvents: trace.loss.events,
      workerRecords,
      memoryPeakMaxBytes: memoryPeakMax,
      peaksUnavailable,
      elapsedUnavailable,
      workerOperations: workerElapsedMeasured + workerElapsedUnavailable,
      workerElapsedMeasured,
      workerElapsedUnavailable,
      workerInterrupted,
      workerElapsedMaxMs: workerElapsedMax,
      workerWorkUnits,
      opens,
      writer,
      writerWork: writerWork(events),
    }),
  });
}

/**
 * The exit cause of a worker that external records prove. A memory limit needs an external
 * memory limit event before the exit. Any other external attribution stands as recorded. With no
 * external exit, or with a claimed limit that no reading proves, the cause is `worker-lost`.
 */
export function provenExit(events: readonly DiagnosticEvent[], worker: number): string {
  let memory = false;
  for (const e of events) {
    if (e.worker !== worker || !external(e)) continue;
    if (e.kind === 'limit-event' && e.code === 'memory') memory = true;
    if (e.kind === 'exit') {
      if (e.code === 'memory-limit') return memory ? 'memory-limit' : 'worker-lost';
      return e.code!;
    }
  }
  return 'worker-lost';
}

/**
 * Checks the trace against the owner evidence of a supervisor run, and takes the phase and
 * attempt of each job from its owner record. The owner record is the authority for the phase: it
 * survives the loss of the worker.
 */
function joinOwner(
  owner: OwnerEvidence,
  events: readonly DiagnosticEvent[],
  jobs: Map<number, JobState>,
  attemptOf: (j: JobState, attempt: number) => AttemptState,
  find: (code: FindingCode, seq: number | null) => void
): void {
  // Each count finding names the trace as a whole, once.
  let unavailable =
    owner.undelivered === null ||
    owner.jobs === null ||
    owner.launched === null ||
    owner.residents === null;
  // An event that an owner could not deliver is a record that the trace lacks.
  let mismatch = owner.undelivered !== null && owner.undelivered > 0;
  for (const c of owner.counts) {
    if (c.count === null) {
      unavailable = true;
      continue;
    }
    let seen = 0;
    // A writer record of the harness is not the owner's event: only supervisor records count.
    const writer = WRITER_KINDS.includes(c.kind);
    for (const e of events)
      if (
        ((e.kind === c.kind && (c.code === null || e.code === c.code)) ||
          (c.kind === 'operation-end' &&
            c.code === 'not-started' &&
            e.kind === 'operation-skipped')) &&
        (!writer || e.author === 'supervisor')
      )
        seen += c.kind === 'replay-commands' ? (e.value ?? 0) : 1;
    if (seen !== c.count) mismatch = true;
  }
  if (unavailable) find('owner-count-unavailable', null);
  if (mismatch) find('owner-count-mismatch', null);
  joinRetirements(owner, events, find);
  if (owner.jobs === null) return;
  const joined = new Map<number, OwnerJob>();
  for (const r of owner.jobs) {
    const j = r.job === null ? undefined : jobs.get(r.job);
    // An owner record of a job that the trace does not hold: the trace lost the job. Two owner
    // records of one job contradict each other.
    if (j === undefined || joined.has(j.job)) {
      find('owner-record-mismatch', j?.startSeq ?? null);
      continue;
    }
    joined.set(j.job, r);
    const tracedPhase = j.lastPhase;
    const started = j.order.length > 0;
    // A started job names its attempt. An attempt that the trace never named is null: it
    // matches no traced attempt. A job that never started names no traced attempt.
    if (
      (started && (r.attempt === null || !j.attempts.has(r.attempt))) ||
      j.end !== r.cause ||
      (tracedPhase !== null && tracedPhase !== r.phase)
    ) {
      find('owner-record-mismatch', j.startSeq);
      continue;
    }
    j.lastPhase = r.phase;
    j.lastAttempt = r.attempt;
    j.ownerAttempt = r.attemptNumber;
  }
  // Check causality by job identity and event order. Admission can return an attempt
  // on withdrawal, move a queued job to a different input, or reset a completed input.
  // Therefore only a job's own traced operation can verify its attempt number.
  const firstSeq = new Map<number, number>();
  const endSeq = new Map<number, number>();
  for (const e of events) {
    if (e.job === null) continue;
    if (!firstSeq.has(e.job)) firstSeq.set(e.job, e.seq);
    if (e.kind === 'end' && !endSeq.has(e.job)) endSeq.set(e.job, e.seq);
  }
  for (const r of joined.values()) {
    if (r.retryOf === undefined) continue;
    const earlier = r.retryOf === null ? undefined : jobs.get(r.retryOf);
    const ended = earlier === undefined ? undefined : endSeq.get(earlier.job);
    const first = r.job === null ? undefined : firstSeq.get(r.job);
    if (
      earlier === undefined ||
      earlier.job === r.job ||
      earlier.end === null ||
      earlier.end === 'completed' ||
      earlier.end === 'refused' ||
      ended === undefined ||
      first === undefined ||
      ended >= first
    )
      find('owner-record-mismatch', earlier?.startSeq ?? null);
  }
  if (owner.jobsFull) return;
  for (const j of jobs.values())
    if (j.end !== null && !joined.has(j.job)) find('owner-record-missing', j.startSeq);
}

/**
 * Retirements against the workers of the run. The supervisor removes a worker from its residents
 * and emits its retirement in one step, so every worker that it created is resident or retired:
 * created = retired + residents. Each worker retires once. A ready worker without a retirement is
 * one of the residents. A worker that was never ready can retire only after a failed launch, so
 * such retirements are at most the created workers less the ready ones. After a close, no worker
 * stays resident.
 */
function joinRetirements(
  owner: OwnerEvidence,
  events: readonly DiagnosticEvent[],
  find: (code: FindingCode, seq: number | null) => void
): void {
  const ready = new Set<number>();
  const retired = new Set<number>();
  let unready = 0;
  for (const e of events)
    if (e.kind === 'worker-ready') ready.add(e.worker!);
    else if (e.kind === 'retire') {
      if (retired.has(e.worker!)) {
        find('retire-unmatched', e.seq);
        return;
      }
      retired.add(e.worker!);
      if (!ready.has(e.worker!)) unready += 1;
    }
  // An unreadable count is already named unavailable.
  if (owner.launched === null || owner.residents === null) return;
  let live = 0;
  for (const w of ready) if (!retired.has(w)) live += 1;
  if (
    retired.size + owner.residents !== owner.launched ||
    live > owner.residents ||
    unready > Math.max(0, owner.launched - ready.size)
  )
    find('retire-unmatched', null);
}
