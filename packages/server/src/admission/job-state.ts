/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Internal state of the admission controller: jobs, session lanes, workers and the
 * identifier-free record of an ended job. Nothing here is exported from the package.
 *
 * A job is one attempt. Each attempt gets a new run-local ordinal, so a late report from an earlier
 * attempt can never reach a later one. A retry names its earlier attempt in `retryOf`.
 */
import {
  type RefusalReason,
  type CancelReason,
  type EndCause,
  type JobPhase,
  type LimitEvent,
  type QueueKind,
  type WorkTrust,
  checkedAdd,
  isCount,
  isPositiveId,
  saturatingAdd,
} from './codes';
import {
  type AdmissionRequest,
  type Intake,
  type JobRecord,
  MAX_CONTENT_CHARS,
} from './controller-types';
import type { Gauge } from './counters';
import type { AdmissionLimits } from './limits';
import type { WorkerMemory } from './memory-budget';
import type { PinLedger } from './pin-ledger';
import {
  type InputEntry,
  type RequestLink,
  type SessionRecord,
  type WorkbookLedger,
  closeInput,
  inputElapsedMs,
  inputTag,
  ledgerKey,
  openInput,
} from './workbook-ledger';

export interface Job {
  readonly ordinal: number;
  readonly seq: number;
  readonly queue: QueueKind;
  readonly trust: WorkTrust;
  readonly tenant: number;
  readonly workbook: number;
  readonly session: number;
  readonly worker: number;
  readonly bodyBytes: number;
  readonly scope: number;
  /** See `AdmissionRequest.readOnly`. */
  readonly readOnly: boolean;
  readonly enqueuedAtMs: number;
  readonly retryOf: number | undefined;
  readonly ledger: WorkbookLedger;
  readonly record: SessionRecord;
  /** The input this job charges. A coalesced calculation moves to its newest revision. */
  input: InputEntry;
  /** Queue wait left on earlier inputs by moves, settled at the end. At most one per request. */
  readonly provisional: { readonly input: InputEntry; readonly ms: number }[];
  /** Every request that this job serves, the first one first. Bounded by `contributorsPerJob`. */
  readonly requests: number[];
  revision: number;
  attempt: number;
  state: 'queued' | 'running' | 'cancelling';
  phase: JobPhase;
  startedAtMs: number | undefined;
  deadlineMs: number;
  ackDeadlineMs: number;
  cancelReason: CancelReason | undefined;
  cpuAttemptMicros: number;
  /** A final reading at the time limit also counts when the host clock lags or the client cancelled. */
  elapsedExhausted?: boolean;
}

export interface Lane {
  readonly session: number;
  readonly ledgerKey: string;
  readonly tenant: number;
  readonly weight: number;
  readonly worker: number;
  calcRunning: Job | undefined;
  calcPending: Job | undefined;
  /** FIFO. Only the head can run. */
  readonly edits: Job[];
  editBytes: number;
  intake: Intake;
}

export interface WorkerState {
  readonly memory: WorkerMemory;
  readonly pins: PinLedger;
  readonly isolated: boolean;
  draining: boolean;
  terminating: boolean;
  calcRunning: Job | undefined;
  editRunning: Job | undefined;
}

/** Causes that count toward quarantine when the job had started. */
export const FAILURE_CAUSES: ReadonlySet<EndCause> = new Set<EndCause>([
  'failed',
  'lost',
  'memory-limit',
  'cpu-limit',
  'pids-limit',
  'terminated',
]);

/** Causes where the worker sent no final CPU reading, so the wall time bounds the charge. */
export const UNREPORTED_CAUSES: ReadonlySet<EndCause> = new Set<EndCause>([
  'lost',
  'terminated',
  'memory-limit',
  'cpu-limit',
  'pids-limit',
]);

const LIMIT_CAUSE: Readonly<Record<Exclude<LimitEvent, 'none' | 'elapsed'>, EndCause>> = {
  memory: 'memory-limit',
  cpu: 'cpu-limit',
  pids: 'pids-limit',
};

/** Attribute a confirmed cut-off only to work that had started on this worker. */
export function lossCause(job: Job, limit: LimitEvent, terminating: boolean): EndCause {
  if (job.startedAtMs === undefined) return 'lost';
  if (limit === 'elapsed') {
    // The executor can stop the job between two host ticks. Preserve an earlier client cancel.
    job.elapsedExhausted = true;
    job.cancelReason ??= 'elapsed-budget';
  } else if (limit !== 'none') return LIMIT_CAUSE[limit];
  return terminating ? 'terminated' : 'lost';
}

/** The record of an ended job. It holds run-local job ordinals and fixed codes only. */
export function jobRecord(job: Job, cause: EndCause, now: number, settled: Settled): JobRecord {
  return Object.freeze({
    job: job.ordinal,
    retryOf: job.retryOf,
    queue: job.queue,
    trust: job.trust,
    attempt: job.attempt,
    phase: job.phase,
    cause,
    cancelReason: job.cancelReason,
    enqueuedAtMs: job.enqueuedAtMs,
    startedAtMs: job.startedAtMs,
    endedAtMs: now,
    queueWaitMs: (job.startedAtMs ?? now) - job.enqueuedAtMs,
    runMs: settled.runMs,
    cpuAttemptMicros: job.cpuAttemptMicros,
    cpuJobMicros: settled.cpuJob,
    elapsedJobMs: settled.elapsedJob,
    contributors: job.requests.length,
  });
}

/** True while a job or a lane of the owner remains (`workbook` absent: any of the tenant). */
export function ownerLive(
  jobs: Iterable<Job>,
  lanes: Iterable<Lane>,
  tenant: number,
  workbook: number | undefined
): boolean {
  const key = workbook === undefined ? undefined : ledgerKey(tenant, workbook);
  for (const job of jobs)
    if (job.tenant === tenant && (workbook === undefined || job.workbook === workbook)) return true;
  for (const lane of lanes)
    if (lane.tenant === tenant && (key ?? lane.ledgerKey) === lane.ledgerKey) return true;
  return false;
}

export function validRequest(req: AdmissionRequest): boolean {
  if (req.queue !== 'calculation' && req.queue !== 'edit') return false;
  if (req.trust !== 'untrusted' && req.trust !== 'trusted-synthetic') return false;
  const ids = [req.tenant, req.workbook, req.session, req.revision, req.request, req.worker];
  for (const id of [...ids, req.scope]) {
    if (!isPositiveId(id)) return false;
  }
  if (!isCount(req.metadataBytes) || !isCount(req.bodyBytes) || !isCount(req.memoryBytes)) {
    return false;
  }
  const readOnly: unknown = req.readOnly;
  if (readOnly !== undefined && typeof readOnly !== 'boolean') return false;
  const tag: unknown = req.inputTag;
  if (tag !== undefined && (typeof tag !== 'string' || !/^[0-9a-f]{64}$/.test(tag))) return false;
  const content: unknown = req.content;
  if (content !== undefined && (typeof content !== 'string' || content.length > MAX_CONTENT_CHARS))
    return false;
  if (req.queue === 'calculation') return req.bodyBytes === 0;
  return req.bodyBytes > 0 && req.memoryBytes >= req.bodyBytes;
}

/** A new live link of a request identity to the job that serves it. */
export function newLink(req: AdmissionRequest, job: number): RequestLink {
  const { queue, revision, bodyBytes, scope, content } = req;
  return { queue, revision, bodyBytes, scope, content, job, live: true, cause: undefined };
}

/** True when a known request identity names the same work: queue, revision, size, scope, content. */
export function sameWork(link: RequestLink, req: AdmissionRequest): boolean {
  return (
    link.queue === req.queue &&
    link.revision === req.revision &&
    link.bodyBytes === req.bodyBytes &&
    link.scope === req.scope &&
    link.content === req.content
  );
}

/**
 * Charges an ended job to its input and releases its holds on the input, session and ledger.
 *
 * Without a final reading, one core for the wall time bounds the CPU. A CPU limit event uses the
 * whole budget. A job that never started is charged no CPU. The input charges elapsed time once
 * per interval in which any of its jobs was live, queue wait included (see `inputElapsedMs`). Only a completion clears the input budget, attempts and failures. A failure, or a
 * stop for an exhausted budget, counts toward quarantine. A typed refusal, or a run that its client
 * cancelled or a newer revision superseded, used no attempt, but its CPU and elapsed time stay
 * charged.
 */
export function settleJob(
  job: Job,
  cause: EndCause,
  now: number,
  limits: AdmissionLimits
): Settled {
  const started = job.startedAtMs !== undefined;
  const runMs = started ? now - (job.startedAtMs ?? now) : 0;
  let charge = job.cpuAttemptMicros;
  if (started && UNREPORTED_CAUSES.has(cause)) {
    charge = Math.max(charge, Math.min(limits.jobCpuMicros, runMs * 1000));
  }
  if (cause === 'cpu-limit') charge = Math.max(charge, limits.jobCpuMicros);
  if (!started) charge = 0;
  const input = job.input;
  input.cpuMicros = saturatingAdd(input.cpuMicros, charge);
  closeInput(input, now);
  if (job.elapsedExhausted) input.elapsedMs = Math.max(input.elapsedMs, limits.jobElapsedMs);
  for (const debt of job.provisional) {
    job.ledger.settleProvisional(debt.input, debt.ms, cause !== 'completed');
  }
  const cpuJob = input.cpuMicros;
  const elapsedJob = input.elapsedMs;
  const budgetStop = job.cancelReason === 'cpu-budget' || job.cancelReason === 'elapsed-budget';
  let quarantined = false;
  if (cause === 'completed') {
    input.cpuMicros = 0;
    input.elapsedMs = 0;
    input.attempts = 0;
    input.failures = 0;
  } else if (started && (FAILURE_CAUSES.has(cause) || (cause === 'cancelled' && budgetStop))) {
    input.failures += 1;
    quarantined = input.failures === limits.quarantineFailures;
  }
  // A typed refusal ends the work normally: no attempt and no failure, but its CPU stays charged,
  // so a correction at the same input gets only the rest of the budget.
  const withdrawn =
    cause === 'refused' ||
    (cause === 'cancelled' &&
      (job.cancelReason === 'client' ||
        job.cancelReason === 'superseded' ||
        job.cancelReason === 'preempted'));
  if (started && withdrawn && input.attempts > 0) input.attempts -= 1;
  job.record.live -= 1;
  job.ledger.live -= 1;
  job.ledger.touchedMs = now;
  return { runMs, charge, cpuJob, elapsedJob, quarantined };
}

/**
 * Moves a queued calculation to the input of a newer revision that joined it. The interval that the
 * old input charges on the move is provisional when this job was its only live job: it is queue
 * wait of work that a newer revision superseded, and a completion retires it. An interval shared
 * with other live jobs, and every earlier charge, stay.
 */
export function moveInput(job: Job, to: InputEntry, now: number): void {
  const from = job.input;
  const solo = from.live === 1;
  const before = from.elapsedMs;
  closeInput(from, now);
  const ms = from.elapsedMs - before;
  if (solo && ms > 0) {
    from.elapsedMs = before;
    from.provisionalMs = saturatingAdd(from.provisionalMs, ms);
    from.debts = (from.debts ?? 0) + 1;
    job.provisional.push({ input: from, ms });
  }
  openInput(to, now);
  job.input = to;
}

/** What `settleJob` charged. The job totals are read before a completion clears the input. */
export interface Settled {
  readonly runMs: number;
  readonly charge: number;
  readonly cpuJob: number;
  readonly elapsedJob: number;
  readonly quarantined: boolean;
}

/**
 * The elapsed budget left to a job at `now`, queue wait included. Two bounds apply: the time charged
 * to its input (earlier attempts and overlapping jobs, each interval once), and the time since this
 * job was admitted. A request that joins the job does not move its admission time, and a move to a
 * newer input keeps the second bound, so coalescing extends nothing.
 */
export function elapsedLeftMs(job: Job, now: number, limits: AdmissionLimits): number {
  return limits.jobElapsedMs - Math.max(inputElapsedMs(job.input, now), now - job.enqueuedAtMs);
}

/**
 * Whether a queued job ends as `expired` before dispatch: its wait reached the queue limit, or no
 * elapsed budget is left to it.
 */
export function queuedExpired(job: Job, now: number, limits: AdmissionLimits): boolean {
  if (job.state !== 'queued') return false;
  return now - job.enqueuedAtMs >= limits.queueExpiryMs || elapsedLeftMs(job, now, limits) <= 0;
}

/** Queue and reservation gauges, counted from the live jobs and workers. */
export function gaugeValues(
  jobs: Iterable<Job>,
  workers: Iterable<WorkerState>
): readonly [Gauge, number][] {
  let queuedCalculations = 0;
  let queuedEdits = 0;
  let runningCalculations = 0;
  let runningEdits = 0;
  let calculationRequests = 0;
  for (const job of jobs) {
    if (job.queue === 'calculation') calculationRequests += job.requests.length;
    const queued = job.state === 'queued';
    if (job.queue === 'calculation') {
      if (queued) queuedCalculations += 1;
      else runningCalculations += 1;
    } else if (queued) queuedEdits += 1;
    else runningEdits += 1;
  }
  let reserved = 0;
  let pinned = 0;
  for (const worker of workers) {
    reserved += worker.memory.reservedBytes;
    pinned += worker.pins.layers;
  }
  return [
    ['queuedCalculations', queuedCalculations],
    ['queuedEdits', queuedEdits],
    ['runningCalculations', runningCalculations],
    ['runningEdits', runningEdits],
    ['reservedBytes', reserved],
    ['pinnedLayers', pinned],
    ['calculationRequests', calculationRequests],
  ];
}

/** The ledger checks for a request that joins `into`. No change. */
export function mergeCheck(req: AdmissionRequest, into: Job): RefusalReason | undefined {
  const link = into.ledger.checkLink(into.record, req.request);
  if (link !== true) return link;
  if (req.revision === into.revision) return undefined;
  const input = into.ledger.checkInput(req.queue, req.revision, inputTag(req));
  return input === true ? undefined : input;
}

/**
 * Running calculations to preempt on exclusive workers: each worker that holds a running
 * calculation and a queued edit at the head of a lane. A calculation that was already asked to
 * stop is not a target, so each calculation gets one preemption.
 */
export function preemptTargets(
  lanes: Iterable<Lane>,
  workers: ReadonlyMap<number, WorkerState>,
  eligible: (job: Job) => boolean
): Job[] {
  const targets: Job[] = [];
  for (const lane of lanes) {
    const head = lane.edits[0];
    if (head?.state !== 'queued' || !eligible(head)) continue;
    const worker = workers.get(lane.worker);
    const calc = worker?.terminating === false ? worker.calcRunning : undefined;
    if (calc?.state === 'running' && !targets.includes(calc)) targets.push(calc);
  }
  return targets;
}

/** Why the queues have no room for a request, or `undefined` when they have room. */
export function capacityRefusal(
  lanes: ReadonlyMap<number, Lane>,
  limits: AdmissionLimits,
  req: AdmissionRequest,
  lane: Lane | undefined
): RefusalReason | undefined {
  if (lane === undefined && lanes.size >= limits.sessionLanes) return 'session-lanes';
  if (req.queue === 'calculation') {
    let global = 0;
    let tenant = 0;
    for (const other of lanes.values()) {
      // Every request counts, also one that joined a run.
      const count =
        (other.calcPending?.requests.length ?? 0) + (other.calcRunning?.requests.length ?? 0);
      global += count;
      if (other.tenant === req.tenant) tenant += count;
    }
    if (global >= limits.calculationGlobal) return 'calculation-global';
    if (tenant >= limits.calculationPerTenant) return 'calculation-tenant';
    return undefined;
  }
  if ((lane?.edits.length ?? 0) >= limits.editBatchesPerSession) return 'edit-batches';
  const bytes = checkedAdd(lane?.editBytes ?? 0, req.bodyBytes);
  if (bytes === undefined) return 'arithmetic';
  if (bytes > limits.editBytesPerSession) return 'edit-bytes';
  return undefined;
}
