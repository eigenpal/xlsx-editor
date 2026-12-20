/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Service admission for calculation and edit work (server-workbook-calculation task 1.3, design
 * section 6). ECMA-376 is silent on scheduling. Design section 1 makes it a project decision.
 *
 * The controller decides on request metadata before any body byte is read. It keeps two queues:
 *
 * - Calculation: global and tenant bounds, one running and one pending run per session, and one
 *   session with live work per workbook. A newer request joins the pending run and cancels a
 *   running run at an older revision. An older request is refused as stale.
 * - Edit: eight batches and 512 KiB per session, with intake paused before the limit.
 *
 * Edits have reserved capacity: their own queue bounds, their own run slot on each worker and an
 * edit-only part of worker memory. Within each queue, tenants share run slots by weighted rotation.
 *
 * Each attempt has its own job ordinal. Each request keeps its identity in the workbook ledger,
 * also when it joins another run, and every request of a run ends with the run's cause. Budgets,
 * attempts and failures belong to the input revision, so no request identity can restart them.
 * A run that was asked to stop never ends as `completed`, so its invalidations stay. The
 * controller returns typed effects, and the supervisor executes them. Every end releases the job's
 * reservations, so release is finite.
 */
import {
  type CancelReason,
  type EndCause,
  type JobPhase,
  JOB_PHASES,
  type LimitEvent,
  type QueueKind,
  type RefusalReason,
  type WorkTrust,
  isCount,
  isPositiveId,
  saturatingAdd,
} from './codes';
import type {
  AdmissionEffect,
  AdmissionRequest,
  AdmissionSizes,
  ControllerOptions,
  FinishReport,
  JobRecord,
  MonotonicClock,
  ProgressReport,
  ProgressResult,
  SubmitResult,
} from './controller-types';
import { AdmissionCounters, type AdmissionCounterSnapshot } from './counters';
import { type IsolationEvidence, type IsolationFault, isolationFault } from './isolation-gate';
import {
  type Job,
  type Lane,
  lossCause,
  type WorkerState,
  capacityRefusal,
  elapsedLeftMs,
  gaugeValues,
  jobRecord,
  mergeCheck,
  moveInput,
  newLink,
  ownerLive,
  preemptTargets,
  queuedExpired,
  sameWork,
  settleJob,
  validRequest,
} from './job-state';
import { ADMISSION_PROFILE, type AdmissionLimits } from './limits';
import { type MemoryResult, type MemorySample, WorkerMemory } from './memory-budget';
import { type LayerKey, PinLedger, type PinHolder, type PinResult } from './pin-ledger';
import { type RotationEntry, WeightedRotation } from './rotation';
import { TenantBuckets } from './token-bucket';
import {
  type InputEntry,
  LedgerTable,
  inputElapsedMs,
  inputTag,
  ledgerKey,
  openInput,
} from './workbook-ledger';

export type WorkerResult =
  | {
      readonly ok: true;
      readonly acceptsUntrusted: boolean;
      readonly fault: IsolationFault | undefined;
    }
  | { readonly ok: false; readonly reason: 'invalid-worker' | 'duplicate-worker' | 'worker-limit' };

export type RetireResult =
  | { readonly ok: true; readonly releasedBytes: number }
  | { readonly ok: false; readonly reason: 'worker-unknown' | 'worker-busy' };

type Refusal = { readonly ok: false; readonly reason: RefusalReason };
const refuse = (reason: RefusalReason): Refusal => ({ ok: false, reason });

type Ended = { readonly known: boolean; readonly effects: readonly AdmissionEffect[] };

export class AdmissionController {
  readonly #clock: MonotonicClock;
  readonly #limits: AdmissionLimits;
  readonly #weightOf: (tenant: number) => number;
  readonly #exclusive: boolean;
  readonly #counters = new AdmissionCounters();
  readonly #workers = new Map<number, WorkerState>();
  readonly #lanes = new Map<number, Lane>();
  /** Workbook ledger key to the one session that has live work for it. */
  readonly #laneByWorkbook = new Map<string, number>();
  readonly #jobs = new Map<number, Job>();
  readonly #ledgers: LedgerTable;
  readonly #rotation: Record<QueueKind, WeightedRotation> = {
    calculation: new WeightedRotation(),
    edit: new WeightedRotation(),
  };
  readonly #queuedByTenant: Record<QueueKind, Map<number, number>> = {
    calculation: new Map(),
    edit: new Map(),
  };
  readonly #retryBuckets: TenantBuckets;
  readonly #records: JobRecord[] = [];
  /** Effects produced outside `dispatch` and `tick`, delivered by the next of those calls. */
  readonly #outbox: AdmissionEffect[] = [];
  #lastMs = 0;
  #nextJob = 1;
  #nextSeq = 1;
  #nextPin = 1;

  constructor(options: ControllerOptions) {
    this.#clock = options.clock;
    this.#limits = options.limits ?? ADMISSION_PROFILE;
    this.#weightOf = options.weightOf ?? (() => 1);
    this.#exclusive = options.exclusiveWorker === true;
    this.#ledgers = new LedgerTable(this.#limits);
    this.#retryBuckets = new TenantBuckets(
      this.#limits.retryBurst,
      this.#limits.retryRefillMs,
      this.#limits.workbookLedgers
    );
    this.#lastMs = this.#now();
  }

  // ---- Workers ------------------------------------------------------------------------------

  /** Registers a launched worker with the isolation evidence that was read before its release. */
  registerWorker(worker: number, evidence: IsolationEvidence): WorkerResult {
    if (!isPositiveId(worker)) return { ok: false, reason: 'invalid-worker' };
    if (this.#workers.has(worker)) return { ok: false, reason: 'duplicate-worker' };
    if (this.#workers.size >= this.#limits.workers) return { ok: false, reason: 'worker-limit' };
    const fault = isolationFault(evidence, this.#limits);
    // The lower of configured and proven limits applies, also for trusted work.
    const proven =
      evidence.kind === 'proven' && isPositiveId(evidence.memoryMaxBytes)
        ? evidence.memoryMaxBytes
        : undefined;
    this.#workers.set(worker, {
      memory: new WorkerMemory(this.#limits, proven),
      pins: new PinLedger(
        this.#limits.pinsPerWorker,
        this.#limits.pinHoldsPerWorker,
        () => this.#nextPin++
      ),
      isolated: fault === undefined,
      draining: false,
      terminating: false,
      calcRunning: undefined,
      editRunning: undefined,
    });
    return { ok: true, acceptsUntrusted: fault === undefined, fault };
  }

  /** Stops new admissions, resident growth and reader pins on a worker. Admitted work continues. */
  drainWorker(worker: number): boolean {
    const state = this.#workers.get(worker);
    if (state === undefined) return false;
    state.draining = true;
    return true;
  }

  /** Removes an idle worker after its exit was verified. Refused while it holds work or pins. */
  retireWorker(worker: number): RetireResult {
    const state = this.#workers.get(worker);
    if (state === undefined) return { ok: false, reason: 'worker-unknown' };
    for (const job of this.#jobs.values()) {
      if (job.worker === worker) return { ok: false, reason: 'worker-busy' };
    }
    if (state.pins.holds > 0) return { ok: false, reason: 'worker-busy' };
    const releasedBytes = state.memory.releaseAll();
    this.#workers.delete(worker);
    this.#gauges();
    return { ok: true, releasedBytes };
  }

  /** Records a memory sample: the external process-group reading and the worker heap. */
  observeMemory(worker: number, sample: MemorySample): boolean {
    const state = this.#workers.get(worker);
    return state !== undefined && state.memory.observe(sample, this.#now());
  }

  /** Sets the resident reservation of a session: parsed store, recovery and serialization. */
  reserveResident(
    worker: number,
    session: number,
    bytes: number,
    trust: WorkTrust
  ): MemoryResult | Refusal {
    const state = this.#workers.get(worker);
    if (state === undefined) return refuse('worker-unknown');
    if (!isPositiveId(session) || !isCount(bytes)) return refuse('invalid-request');
    if (trust === 'untrusted' && !state.isolated) return refuse('isolation-unproven');
    const now = this.#now();
    // A draining worker takes no new resident session and no growth of an existing one.
    const held = state.memory.residentOf(session);
    if ((state.draining || state.terminating) && bytes > held) return refuse('worker-draining');
    const result = state.memory.setResident(session, bytes, trust === 'untrusted', now);
    this.#gauges();
    return result;
  }

  /**
   * Records that a session's resident memory is allocated, so the worker sample now includes it.
   * Until then, and after each change, the reservation adds to the sample.
   */
  confirmResident(worker: number, session: number): boolean {
    const confirmed = this.#workers.get(worker)?.memory.confirmResident(session) ?? false;
    this.#gauges();
    return confirmed;
  }

  // ---- Pins ---------------------------------------------------------------------------------

  pin(worker: number, key: LayerKey, holder: PinHolder): PinResult | Refusal {
    const state = this.#workers.get(worker);
    if (state === undefined) return refuse('worker-unknown');
    if (
      !isPositiveId(key.session) ||
      !isPositiveId(key.revision) ||
      !isPositiveId(key.generation)
    ) {
      return refuse('invalid-request');
    }
    // A draining worker still pins for publication and saves of admitted work, never for readers.
    if (state.terminating || (state.draining && holder === 'reader')) {
      this.#counters.add('pinRefused');
      return refuse('worker-draining');
    }
    const result = state.pins.pin(key, holder, this.#now());
    if (!result.ok) this.#counters.add('pinRefused');
    else {
      this.#counters.add(result.shared ? 'pinsShared' : 'pinsTaken');
      if (result.dropped.length > 0) this.#counters.add('pinsDropped', result.dropped.length);
    }
    this.#gauges();
    return result;
  }

  touchPin(worker: number, pin: number): boolean {
    return this.#workers.get(worker)?.pins.touch(pin, this.#now()) ?? false;
  }

  unpin(worker: number, pin: number): boolean {
    const released = this.#workers.get(worker)?.pins.unpin(pin) ?? false;
    this.#gauges();
    return released;
  }

  // ---- Requests -----------------------------------------------------------------------------

  /** Decides on request metadata before any body byte is read. */
  submit(request: AdmissionRequest): SubmitResult {
    const now = this.#now();
    this.#counters.add('submitted');
    // Expire first, so a request never joins a run that has already waited too long.
    this.#expire(now, this.#outbox);
    const result = this.#admit(request, now);
    if (!result.ok) this.#counters.refuse(result.reason);
    else if (result.outcome === 'queued') this.#counters.add('admitted');
    else if (result.outcome === 'coalesced') this.#counters.add('coalesced');
    this.#gauges();
    return result;
  }

  /** Starts as many queued jobs as the run slots allow, edits first, tenants in rotation. */
  dispatch(): AdmissionEffect[] {
    const now = this.#now();
    const effects = this.#drainOutbox();
    this.#expire(now, effects);
    if (this.#exclusive) {
      const eligible = (job: Job) => this.#spent(job.input, now) === undefined;
      for (const calc of preemptTargets(this.#lanes.values(), this.#workers, eligible)) {
        this.#requestCancel(calc, 'preempted', now, effects);
      }
    }
    this.#dispatchQueue('edit', now, effects);
    this.#dispatchQueue('calculation', now, effects);
    this.#gauges();
    return effects;
  }

  /**
   * Records progress of a running attempt. `worker` is the worker whose channel delivered the
   * report. Phases only move forward. `forward` says whether the update may go to the client under
   * the progress rate of its session. A report for an ended, unknown or other worker's attempt is
   * `known: false`.
   */
  progress(job: number, worker: number, report: ProgressReport): ProgressResult {
    const now = this.#now();
    const state = this.#running(job, worker);
    if (state === undefined) return { known: false };
    const effects: AdmissionEffect[] = [];
    const next = JOB_PHASES.indexOf(report.phase);
    const cpuValid = isCount(report.cpuMicros);
    // A report that goes back in phase or CPU is stale: it updates nothing and is not forwarded.
    const current =
      next >= JOB_PHASES.indexOf(state.phase) &&
      next >= 0 &&
      cpuValid &&
      report.cpuMicros >= state.cpuAttemptMicros;
    if (next >= 0 && next >= JOB_PHASES.indexOf(state.phase)) state.phase = report.phase;
    if (cpuValid && report.cpuMicros > state.cpuAttemptMicros) {
      state.cpuAttemptMicros = report.cpuMicros;
    }
    if (saturatingAdd(state.input.cpuMicros, state.cpuAttemptMicros) >= this.#limits.jobCpuMicros) {
      this.#requestCancel(state, 'cpu-budget', now, effects);
    }
    if (now >= state.deadlineMs) this.#requestCancel(state, 'elapsed-budget', now, effects);
    // Only a current report of a run that nobody asked to stop reaches the client.
    const forward = current && state.state === 'running' && state.record.progress.take(now);
    this.#counters.add(forward ? 'progressForwarded' : 'progressSuppressed');
    return { known: true, forward, effects };
  }

  /**
   * Ends a running attempt with the worker's outcome and final CPU reading. The checks run in one
   * order before the outcome counts: the final CPU against the budget, then the elapsed deadline,
   * then an earlier stop request. A calculation that fails any of them ends as `cancelled`, even
   * when the worker reports `completed`, so its result is not published and its invalidations stay.
   * An edit keeps its reported outcome, because a completed edit can already be durable; the
   * writer receipt decides it. A report for another worker's attempt is `known: false`.
   */
  finish(job: number, worker: number, report: FinishReport): Ended {
    const now = this.#now();
    const state = this.#running(job, worker);
    if (state === undefined) return { known: false, effects: [] };
    const effects: AdmissionEffect[] = [];
    if (isCount(report.cpuMicros) && report.cpuMicros > state.cpuAttemptMicros)
      state.cpuAttemptMicros = report.cpuMicros;
    if (report.elapsedExhausted) state.elapsedExhausted = true;
    if (state.cancelReason === undefined) {
      const cpu = saturatingAdd(state.input.cpuMicros, state.cpuAttemptMicros);
      let late: CancelReason | undefined;
      // As in `progress`, a budget is used up at the limit. A run that never began had less than
      // the one whole millisecond that a start needs.
      const ends = report.notStarted === true ? state.deadlineMs - 1 : state.deadlineMs;
      if (cpu >= this.#limits.jobCpuMicros) late = 'cpu-budget';
      else if (report.elapsedExhausted || now > ends || now >= state.deadlineMs)
        late = 'elapsed-budget';
      if (late !== undefined) {
        state.cancelReason = late;
        this.#counters.cancel(late);
      }
    }
    // An attempt that never began withdraws, unless a budget or a cancel stopped it first.
    if (state.cancelReason === undefined && report.notStarted === true) {
      state.cancelReason = 'client';
      this.#counters.cancel('client');
    }
    // An acknowledgement after the deadline counts as missing, the same as when `tick` runs first:
    // the worker is terminated, whatever order the two calls arrive in.
    const host = this.#workers.get(state.worker);
    if (state.state === 'cancelling' && now >= state.ackDeadlineMs && host?.terminating === false) {
      host.terminating = true;
      this.#counters.add('terminateRequested');
      effects.push({ kind: 'terminate', worker: state.worker, reason: 'cancel-timeout' });
    }
    const stopped = state.cancelReason !== undefined;
    const outcome = report.outcome;
    const success = outcome === 'completed' || outcome === 'refused';
    // A durable edit that succeeded stays a success. A calculation or a read was only asked to stop.
    const undo = state.queue === 'calculation' || state.readOnly;
    const cause = success && stopped && undo ? 'cancelled' : outcome;
    this.#end(state, cause, now, effects);
    this.#gauges();
    return { known: true, effects };
  }

  /**
   * Cancels a job. `client`: its client asked. `preempted`: the supervisor stops a calculation so
   * that edits can run; an edit cannot be preempted, and the call then changes nothing. A queued
   * job ends now. A running job gets a cancel effect. Neither reason is a fault, an attempt or a
   * retry incident, and the CPU that a running job used stays charged to its input.
   */
  cancel(job: number, reason: 'client' | 'preempted' = 'client'): Ended {
    const now = this.#now();
    const state = this.#jobs.get(job);
    if (state === undefined) return { known: false, effects: [] };
    const effects: AdmissionEffect[] = [];
    if (reason === 'preempted' && state.queue !== 'calculation') return { known: true, effects };
    if (state.state === 'queued') {
      state.cancelReason = reason;
      this.#counters.cancel(reason);
      this.#end(state, 'cancelled', now, effects);
    } else this.#requestCancel(state, reason, now, effects);
    this.#gauges();
    return { known: true, effects };
  }

  /** Applies deadlines: queue expiry, elapsed budget and the cancellation acknowledgement. */
  tick(): AdmissionEffect[] {
    const now = this.#now();
    const effects = this.#drainOutbox();
    this.#expire(now, effects);
    for (const job of this.#ordered()) {
      if (job.state === 'running' && now >= job.deadlineMs) {
        this.#requestCancel(job, 'elapsed-budget', now, effects);
      }
    }
    for (const [ordinal, worker] of this.#workers) {
      if (worker.terminating) continue;
      for (const job of this.#jobs.values()) {
        if (job.worker !== ordinal || job.state !== 'cancelling' || now < job.ackDeadlineMs)
          continue;
        worker.terminating = true;
        this.#counters.add('terminateRequested');
        effects.push({ kind: 'terminate', worker: ordinal, reason: 'cancel-timeout' });
        break;
      }
    }
    this.#retryBuckets.prune(now);
    this.#gauges();
    return effects;
  }

  /**
   * Records a worker exit after isolation reclaimed its group. `limit` is the independent limit
   * event that isolation read, if any. Without one, a started job ends as `lost` (or `terminated`
   * after a cancel timeout). Every reservation and pin of the worker is released.
   */
  workerLost(worker: number, limit: LimitEvent): Ended {
    const now = this.#now();
    const state = this.#workers.get(worker);
    if (state === undefined) return { known: false, effects: [] };
    const effects = this.#drainOutbox();
    for (const job of this.#ordered()) {
      if (job.worker !== worker) continue;
      this.#end(job, lossCause(job, limit, state.terminating), now, effects);
    }
    state.memory.releaseAll();
    state.pins.releaseAll();
    this.#workers.delete(worker);
    this.#counters.add('workerLosses');
    this.#gauges();
    return { known: true, effects };
  }

  // ---- Observation --------------------------------------------------------------------------

  counters(): AdmissionCounterSnapshot {
    return this.#counters.snapshot();
  }

  /** Ended jobs, oldest first, without identifiers. */
  records(): readonly JobRecord[] {
    return [...this.#records];
  }

  /**
   * True only when admission holds nothing that can affect the owner (`workbook` absent: the
   * tenant itself): no job, no lane, no charged ledger and, for a tenant, no retry limit. Then it
   * drops the owner's ledgers (`LedgerTable.forget`). On `false` nothing changes.
   */
  ownerForgotten(tenant: number, workbook: number | undefined): boolean {
    if (ownerLive(this.#jobs.values(), this.#lanes.values(), tenant, workbook)) return false;
    if (workbook === undefined && this.#retryBuckets.holds(tenant, this.#now())) return false;
    return this.#ledgers.forget(tenant, workbook);
  }

  /**
   * Whether a session can take work for this tenant and workbook, as `submit` would decide its
   * session part: `invalid-request` while the workbook ledger keeps another owner for the session
   * (with its retry and expiry records), `request-expired` for a session id that the ledger
   * already expired, else `accepted`. A full ledger is transient and passes. Changes nothing,
   * and makes no ledger, record or owner for a key that never had work.
   */
  sessionStatus(
    session: number,
    tenant: number,
    workbook: number
  ): 'accepted' | 'invalid-request' | 'request-expired' {
    return this.#ledgers.sessionStatus(session, tenant, workbook);
  }

  /** The last confirmed phase and attempt of a live job, without identifiers. */
  lastConfirmed(
    job: number
  ):
    | { readonly phase: JobPhase; readonly attempt: number; readonly state: Job['state'] }
    | undefined {
    const state = this.#jobs.get(job);
    return state === undefined
      ? undefined
      : { phase: state.phase, attempt: state.attempt, state: state.state };
  }

  /** Sizes of the bounded tables, for tests and operational checks. */
  sizes(): AdmissionSizes {
    return {
      ...this.#ledgers.sizes(),
      lanes: this.#lanes.size,
      jobs: this.#jobs.size,
      retryBuckets: this.#retryBuckets.size,
    };
  }

  // ---- Admission ----------------------------------------------------------------------------

  #running(job: number, worker: number): Job | undefined {
    const state = this.#jobs.get(job);
    if (state === undefined || state.state === 'queued' || state.worker !== worker)
      return undefined;
    return state;
  }

  #now(): number {
    const value = this.#clock.nowMs();
    if (!Number.isFinite(value) || value < this.#lastMs) {
      this.#counters.add('clockRegressions');
      return this.#lastMs;
    }
    this.#lastMs = value;
    return value;
  }

  #admit(req: AdmissionRequest, now: number): SubmitResult {
    if (!validRequest(req)) return refuse('invalid-request');
    const limits = this.#limits;
    if (req.metadataBytes > limits.metadataBytes) return refuse('metadata-too-large');
    const worker = this.#workers.get(req.worker);
    if (worker === undefined) return refuse('worker-unknown');
    if (worker.draining || worker.terminating) return refuse('worker-draining');
    if (req.trust === 'untrusted' && !worker.isolated) return refuse('isolation-unproven');
    const weight = this.#weightOf(req.tenant);
    if (!Number.isSafeInteger(weight) || weight < 1 || weight > limits.tenantWeightMax) {
      return refuse('invalid-request');
    }
    const key = ledgerKey(req.tenant, req.workbook);
    const owner = this.#ledgers.owner(req.session);
    if (owner !== undefined && owner !== key) return refuse('invalid-request');
    const lane = this.#lanes.get(req.session);
    if (lane !== undefined && lane.worker !== req.worker) return refuse('invalid-request');
    const busy = this.#laneByWorkbook.get(key);
    if (busy !== undefined && busy !== req.session) return refuse('workbook-pending');

    if (this.#outbox.length >= limits.pendingEffects) return refuse('effects-backlog');

    // Identity: a known request is a duplicate, a retry, a reuse or expired.
    const ledger = this.#ledgers.get(key);
    const record = ledger?.session(req.session, false, now);
    if (record === 'request-expired' || record === 'ledger-full') return refuse(record);
    const link =
      record === undefined || ledger === undefined ? undefined : ledger.link(record, req.request);
    if (link === 'request-expired') return refuse(link);
    let retryOf: number | undefined;
    let incident = false;
    if (link !== undefined) {
      if (!sameWork(link, req)) return refuse('request-reused');
      if (link.live) {
        const live = this.#jobs.get(link.job);
        if (live === undefined || lane === undefined) return refuse('request-reused');
        return this.#accepted('duplicate', live, lane, []);
      }
      // A completion and a typed refusal are final answers for a request. Only a correction with
      // a new identity runs again.
      if (link.cause === 'completed' || link.cause === 'refused')
        return refuse('duplicate-request');
      retryOf = link.job;
      // A preempted request runs again without a retry token and is not counted as a retry.
      incident = link.cancelReason !== 'preempted';
    }

    // The input budget and failures, shared by every request for this revision.
    const input = ledger?.input(req.queue, req.revision, false, inputTag(req));
    if (input === 'request-expired' || input === 'ledger-full') return refuse(input);
    const spent = input === undefined ? undefined : this.#spent(input, now);
    if (spent !== undefined) return refuse(spent);

    // A calculation joins the pending run, or the running run at the same revision.
    let into: Job | undefined;
    if (req.queue === 'calculation' && lane !== undefined) {
      const newest = Math.max(lane.calcPending?.revision ?? 0, lane.calcRunning?.revision ?? 0);
      if (req.revision < newest) return refuse('stale-revision');
      const running = lane.calcRunning;
      into = lane.calcPending;
      if (into === undefined && running?.state === 'running' && req.revision === running.revision) {
        into = running;
      }
    }
    if (into !== undefined) {
      if (into.trust !== req.trust) return refuse('invalid-request');
      if (into.scope !== req.scope) return refuse('scope-conflict');
      if (into.requests.length >= limits.contributorsPerJob) return refuse('contributors');
    }

    // Every check below changes nothing. The commit runs only after all of them pass.
    const capacity = capacityRefusal(this.#lanes, limits, req, lane);
    if (capacity !== undefined) return refuse(capacity);
    const use = req.queue === 'edit' ? 'edit' : 'calculation';
    const fresh = req.trust === 'untrusted';
    const grow =
      into === undefined
        ? req.memoryBytes
        : Math.max(0, req.memoryBytes - worker.memory.jobBytesOf(into.ordinal));
    const fit = worker.memory.fits(grow, use, fresh, now);
    if (!fit.ok) return refuse(fit.reason);
    const tables = into === undefined ? this.#ledgers.check(req, now) : mergeCheck(req, into);
    if (tables !== undefined) return refuse(tables);
    if (incident && !this.#retryBuckets.take(req.tenant, now)) {
      return refuse('retry-rate');
    }
    if (incident) this.#counters.add('retries');
    if (into !== undefined && lane !== undefined) return this.#merge(req, into, lane, worker, now);
    return this.#create(req, retryOf, key, weight, lane, worker, now);
  }

  /** Commits a new job after every check passed. */
  #create(
    req: AdmissionRequest,
    retryOf: number | undefined,
    key: string,
    weight: number,
    lane: Lane | undefined,
    worker: WorkerState,
    now: number
  ): SubmitResult {
    const tables = this.#ledgers.tables(req, now);
    if (typeof tables === 'string') return refuse(tables);
    const ordinal = this.#nextJob++;
    tables.ledger.addLink(tables.record, req.request, newLink(req, ordinal));
    const use = req.queue === 'edit' ? 'edit' : 'calculation';
    worker.memory.reserveJob(ordinal, req.memoryBytes, use, req.trust === 'untrusted', now);
    const job: Job = {
      ordinal,
      seq: this.#nextSeq++,
      queue: req.queue,
      trust: req.trust,
      tenant: req.tenant,
      workbook: req.workbook,
      session: req.session,
      worker: req.worker,
      bodyBytes: req.bodyBytes,
      scope: req.scope,
      readOnly: req.readOnly === true,
      enqueuedAtMs: now,
      retryOf,
      ledger: tables.ledger,
      record: tables.record,
      input: tables.input,
      requests: [req.request],
      revision: req.revision,
      attempt: tables.input.attempts + 1,
      state: 'queued',
      phase: 'queued',
      startedAtMs: undefined,
      deadlineMs: 0,
      ackDeadlineMs: 0,
      cancelReason: undefined,
      cpuAttemptMicros: 0,
      provisional: [],
    };
    tables.ledger.live += 1;
    tables.ledger.touchedMs = now;
    tables.record.live += 1;
    openInput(tables.input, now);
    const target = lane ?? this.#openLane(req, key, weight);
    this.#jobs.set(ordinal, job);
    this.#bumpQueued(job.queue, job.tenant, 1);
    const effects: AdmissionEffect[] = [];
    if (job.queue === 'calculation') {
      target.calcPending = job;
      this.#supersede(target, now, effects);
    } else {
      target.edits.push(job);
      target.editBytes += job.bodyBytes;
      this.#updateIntake(target);
    }
    return this.#accepted('queued', job, target, effects);
  }

  /** Why an input cannot run now, or `undefined` when it can. */
  #spent(input: InputEntry, now: number): RefusalReason | undefined {
    const limits = this.#limits;
    if (input.failures >= limits.quarantineFailures) return 'quarantined';
    if (input.attempts >= limits.attemptsPerJob) return 'attempts';
    // Only whole microseconds can cross the worker boundary. Keep exact ledger charges.
    if (Math.ceil(input.cpuMicros) >= limits.jobCpuMicros) return 'cpu-budget';
    if (inputElapsedMs(input, now) >= limits.jobElapsedMs) return 'elapsed-budget';
    return undefined;
  }

  /** Commits a request that joins `into`, after every check passed. */
  #merge(
    req: AdmissionRequest,
    into: Job,
    lane: Lane,
    worker: WorkerState,
    now: number
  ): SubmitResult {
    let input = into.input;
    if (req.revision !== into.revision) {
      const found = into.ledger.input(req.queue, req.revision, true, inputTag(req));
      if (typeof found !== 'object') return refuse(found ?? 'ledger-full');
      input = found;
    }
    into.ledger.addLink(into.record, req.request, newLink(req, into.ordinal));
    worker.memory.growJob(
      into.ordinal,
      req.memoryBytes,
      'calculation',
      req.trust === 'untrusted',
      now
    );
    if (input !== into.input) {
      moveInput(into, input, now);
      into.revision = req.revision;
      into.attempt = input.attempts + 1;
    }
    into.requests.push(req.request);
    into.ledger.touchedMs = now;
    const effects: AdmissionEffect[] = [];
    this.#supersede(lane, now, effects);
    return this.#accepted('coalesced', into, lane, effects);
  }

  /** Cancels a running calculation that a newer pending revision supersedes. */
  #supersede(lane: Lane, now: number, effects: AdmissionEffect[]): void {
    const running = lane.calcRunning;
    const pending = lane.calcPending;
    if (running === undefined || pending === undefined) return;
    if (running.state !== 'running' || pending.revision <= running.revision) return;
    this.#counters.add('superseded');
    this.#requestCancel(running, 'superseded', now, effects);
  }

  #openLane(req: AdmissionRequest, key: string, weight: number): Lane {
    const lane: Lane = {
      session: req.session,
      ledgerKey: key,
      tenant: req.tenant,
      weight,
      worker: req.worker,
      calcRunning: undefined,
      calcPending: undefined,
      edits: [],
      editBytes: 0,
      intake: 'open',
    };
    this.#lanes.set(req.session, lane);
    this.#laneByWorkbook.set(key, req.session);
    return lane;
  }

  #accepted(
    outcome: 'queued' | 'coalesced' | 'duplicate',
    job: Job,
    lane: Lane,
    effects: AdmissionEffect[]
  ): SubmitResult {
    return {
      ok: true,
      outcome,
      job: job.ordinal,
      attempt: job.attempt,
      intake: lane.intake,
      effects,
    };
  }

  #updateIntake(lane: Lane): void {
    const limits = this.#limits;
    const over =
      lane.edits.length >= limits.editPauseBatches || lane.editBytes >= limits.editPauseBytes;
    if (over && lane.intake === 'open') {
      lane.intake = 'paused';
      this.#counters.add('intakePaused');
    }
  }

  // ---- Dispatch and end ---------------------------------------------------------------------

  #dispatchQueue(queue: QueueKind, now: number, effects: AdmissionEffect[]): void {
    for (;;) {
      const eligible: RotationEntry[] = [];
      const oldest = new Map<number, Job>();
      for (const lane of this.#lanes.values()) {
        const job = this.#ready(lane, queue);
        if (job === undefined) continue;
        if (this.#spent(job.input, now) === undefined && !this.#fitsNow(job, now)) {
          this.#counters.add('startsDeferred');
          continue;
        }
        const held = oldest.get(lane.tenant);
        if (held === undefined) {
          oldest.set(lane.tenant, job);
          eligible.push({ tenant: lane.tenant, weight: lane.weight });
        } else if (job.seq < held.seq) oldest.set(lane.tenant, job);
      }
      const tenant = this.#rotation[queue].pick(eligible);
      const job = tenant === undefined ? undefined : oldest.get(tenant);
      if (job === undefined) return;
      // An input can fail or use its budget while a job waits. Such a job never starts.
      const spent = this.#spent(job.input, now);
      if (spent === undefined) this.#start(job, now, effects);
      else
        this.#end(job, spent === 'quarantined' ? 'quarantined' : 'budget-exhausted', now, effects);
    }
  }

  #ready(lane: Lane, queue: QueueKind): Job | undefined {
    const worker = this.#workers.get(lane.worker);
    if (worker === undefined || worker.terminating) return undefined;
    const busy = worker.editRunning !== undefined || worker.calcRunning !== undefined;
    if (this.#exclusive && busy) return undefined;
    if (queue === 'edit') {
      const head = lane.edits[0];
      return worker.editRunning === undefined && head?.state === 'queued' ? head : undefined;
    }
    if (worker.calcRunning !== undefined || lane.calcRunning !== undefined) return undefined;
    return lane.calcPending;
  }

  /**
   * Rechecks a queued job against the current samples and reservations before it starts. Its own
   * reservation is already counted, so the check adds nothing. A job that does not fit waits, and
   * queue expiry ends it if the pressure stays.
   */
  #fitsNow(job: Job, now: number): boolean {
    const worker = this.#workers.get(job.worker);
    if (worker === undefined) return false;
    const use = job.queue === 'edit' ? 'edit' : 'calculation';
    return worker.memory.fits(0, use, job.trust === 'untrusted', now).ok;
  }

  #start(job: Job, now: number, effects: AdmissionEffect[]): void {
    const lane = this.#lanes.get(job.session);
    const worker = this.#workers.get(job.worker);
    if (lane === undefined || worker === undefined) return;
    const limits = this.#limits;
    job.input.attempts += 1;
    job.attempt = job.input.attempts;
    job.state = 'running';
    job.startedAtMs = now;
    job.deadlineMs = now + Math.max(0, elapsedLeftMs(job, now, limits));
    this.#bumpQueued(job.queue, job.tenant, -1);
    if (job.queue === 'calculation') {
      lane.calcPending = undefined;
      lane.calcRunning = job;
      worker.calcRunning = job;
      this.#counters.add('dispatchedCalculation');
    } else {
      worker.editRunning = job;
      this.#counters.add('dispatchedEdit');
    }
    this.#counters.add('queueWaitMs', now - job.enqueuedAtMs);
    effects.push({
      kind: 'start',
      job: job.ordinal,
      queue: job.queue,
      attempt: job.attempt,
      tenant: job.tenant,
      workbook: job.workbook,
      session: job.session,
      revision: job.revision,
      requests: [...job.requests],
      worker: job.worker,
      retryOf: job.retryOf,
      deadlineMs: job.deadlineMs,
      cpuRemainingMicros: Math.max(0, limits.jobCpuMicros - Math.ceil(job.input.cpuMicros)),
    });
  }

  #requestCancel(job: Job, reason: CancelReason, now: number, effects: AdmissionEffect[]): void {
    if (job.state !== 'running') return;
    job.state = 'cancelling';
    job.cancelReason = reason;
    job.ackDeadlineMs = now + this.#limits.cancelAckMs;
    this.#counters.cancel(reason);
    this.#counters.add('cancelRequested');
    effects.push({
      kind: 'cancel',
      job: job.ordinal,
      worker: job.worker,
      reason,
      ackDeadlineMs: job.ackDeadlineMs,
    });
  }

  #expire(now: number, effects: AdmissionEffect[]): void {
    for (const job of this.#ordered()) {
      if (queuedExpired(job, now, this.#limits)) this.#end(job, 'expired', now, effects);
    }
  }

  /** Ends a job in any state and releases everything it holds. */
  #end(job: Job, cause: EndCause, now: number, effects: AdmissionEffect[]): void {
    const limits = this.#limits;
    const lane = this.#lanes.get(job.session);
    const worker = this.#workers.get(job.worker);
    if (job.state === 'queued') this.#bumpQueued(job.queue, job.tenant, -1);
    if (lane !== undefined) {
      if (lane.calcPending === job) lane.calcPending = undefined;
      if (lane.calcRunning === job) lane.calcRunning = undefined;
      const index = lane.edits.indexOf(job);
      if (index >= 0) {
        lane.edits.splice(index, 1);
        lane.editBytes -= job.bodyBytes;
      }
    }
    if (worker !== undefined) {
      if (worker.calcRunning === job) worker.calcRunning = undefined;
      if (worker.editRunning === job) worker.editRunning = undefined;
      worker.memory.releaseJob(job.ordinal);
    }
    this.#jobs.delete(job.ordinal);

    const settled = settleJob(job, cause, now, limits);
    if (settled.quarantined) this.#counters.add('quarantinedRevisions');
    for (const request of job.requests) {
      const link = job.record.links.get(request);
      if (link === undefined || link.job !== job.ordinal) continue;
      link.live = false;
      link.cause = cause;
      link.cancelReason = job.cancelReason;
    }
    const charge = settled.charge;
    this.#counters.add(cause === 'completed' ? 'cpuUsefulMicros' : 'cpuDiscardedMicros', charge);
    this.#counters.end(cause);
    if (this.#records.length >= limits.records) this.#records.shift();
    this.#records.push(jobRecord(job, cause, now, settled));
    effects.push({
      kind: 'ended',
      job: job.ordinal,
      queue: job.queue,
      session: job.session,
      requests: [...job.requests],
      cause,
      ...(job.cancelReason === undefined ? {} : { cancelReason: job.cancelReason }),
      invalidationsRetained: job.queue === 'calculation' && cause !== 'completed',
    });
    if (lane === undefined) return;
    if (
      lane.intake === 'paused' &&
      lane.edits.length < limits.editPauseBatches &&
      lane.editBytes < limits.editPauseBytes
    ) {
      lane.intake = 'open';
      this.#counters.add('intakeResumed');
      effects.push({ kind: 'resume-intake', session: lane.session });
    }
    if (
      lane.calcPending === undefined &&
      lane.calcRunning === undefined &&
      lane.edits.length === 0
    ) {
      this.#lanes.delete(lane.session);
      if (this.#laneByWorkbook.get(lane.ledgerKey) === lane.session) {
        this.#laneByWorkbook.delete(lane.ledgerKey);
      }
    }
  }

  #ordered(): Job[] {
    return [...this.#jobs.values()].sort((a, b) => a.seq - b.seq);
  }

  #drainOutbox(): AdmissionEffect[] {
    return this.#outbox.splice(0);
  }

  #bumpQueued(queue: QueueKind, tenant: number, delta: number): void {
    const map = this.#queuedByTenant[queue];
    const next = (map.get(tenant) ?? 0) + delta;
    if (next > 0) map.set(tenant, next);
    else {
      map.delete(tenant);
      this.#rotation[queue].forget(tenant);
    }
  }

  #gauges(): void {
    for (const [gauge, value] of gaugeValues(this.#jobs.values(), this.#workers.values())) {
      this.#counters.gauge(gauge, value);
    }
  }
}
