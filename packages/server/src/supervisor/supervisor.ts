/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The production supervisor (server-workbook-calculation task 1.3, design section 6; spec
 * "Bounded resource use", "Causal server diagnostics" and "Safe diagnostic isolation").
 * ECMA-376 is silent on scheduling, transport and budgets: design section 1 makes them project
 * decisions, and the synthetic cases in `__tests__` are the evidence.
 *
 * Admission checks metadata before body bytes. Only residency starts and stops workers.
 * The executor enforces hard limits. The supervisor forwards bounded transport pages
 * without assembling a workbook or a result.
 *
 * Every request is `untrusted`. No option, request field or workbook setting changes that, and
 * no request can name an isolation flag, a payload mode or an effect. A worker accepts work only
 * after the executor's proof object passes the port check and admission's profile check.
 */
import { AdmissionController } from '../admission/controller';
import type { AdmissionEffect } from '../admission/controller-types';
import type {
  CheckpointContext,
  CheckpointOutcome,
  ExitContext,
  ExitOutcome,
  LaunchContext,
  LaunchOutcome,
  ResidencyHooks,
} from '../residency/hooks';
import { ResidencyManager } from '../residency/manager';
import { checkOptions, sessionHandoff } from './session-options';
import { WriterStorage } from './writer-storage';
import { WriterCoordinator } from './writer-coordinator';
import type { WriteRequest, WriteResult } from './writer-types';
import type { SaveIntent, SaveRequest, SaveResult } from './save-types';
import { commandPlan } from './command-plan';
import { StorageLedger } from '../residency/storage-ledger';
import type { ResidencyReason } from '../residency/types';
import { InFlightBudget } from '../transport/budget';
import type { TransportClock } from '../transport/clock';
import {
  type ComposeFault,
  type Result,
  type RetireCause,
  type SupervisorRefusal,
  isPositiveId,
} from './codes';
import { isExecutorProof } from '../isolation/proof';
import type { ResidentExecutorPort, ResidentOutcome, ResidentRecord } from './executor-port';
import type { SupervisorLimits } from './limits';
import { maintenance } from './maintenance';
import {
  Transitions,
  beganEvent,
  deferredSink,
  dropResumes,
  firstSample,
  maintenanceDeps,
  keyRefusal,
  newJobEntry,
  newResident,
  openWorkerLink,
  refusal,
  type RefusalArgs,
  activeOperations,
  emitOperation,
  callSink,
  releaseLease,
  releaseReply,
  retiredEvent,
  executionGate,
  finishReport,
  forgetOwner,
  stopQueued,
  snapshotCommand,
  snapshotKey,
  stopWorker,
} from './wiring';
import { ReclaimLedger } from './reclaim';
import type { OperationResult } from './runner';
import {
  type JobEntry,
  type Resident,
  type OpenRequest,
  type OpenedSession,
  type SessionResult,
  type SubmitResult,
  type SupervisorCloseReport,
  type SupervisorCommand,
  type ScheduledCommand,
  type SupervisorCounters,
  type SupervisorOptions,
  limitOf,
  servesWork,
  memoryReading,
  sampleMark,
  progressPhase,
} from './supervisor-types';
import { SupervisorTelemetry } from './telemetry';
import { type Staged, WorkbookSessions } from './workbook-sessions';

export type {
  CommandSink,
  OpenRequest,
  OpenedSession,
  SessionKeyInput,
  SessionResult,
  SubmitResult,
  SupervisorCloseReport,
  SupervisorCounters,
  SupervisorCommand,
  SupervisorOptions,
} from './supervisor-types';

export class WorkbookSupervisor {
  readonly limits: SupervisorLimits;
  readonly #executor: ResidentExecutorPort;
  readonly #writers: WriterStorage | undefined;
  readonly #edits?: WriterCoordinator;
  readonly #measureWorkbookOpen: boolean;
  readonly #clock: TransportClock;
  readonly #admission: AdmissionController;
  readonly #residency: ResidencyManager;
  readonly #budget: InFlightBudget;
  readonly #telemetry: SupervisorTelemetry;
  readonly #workbooks: WorkbookSessions;
  readonly #onIntakeOpen: ((session: number) => void) | undefined;
  readonly #bySession = new Map<number, Resident>();
  readonly #byWorker = new Map<number, Resident>();
  readonly #jobs = new Map<number, JobEntry>();
  readonly #requests = new Map<string, number>();
  readonly #proofs = new WeakSet<object>();
  /** Workers whose cleanup was not verified hold their slots here until a clean reap. */
  readonly #reclaim: ReclaimLedger;
  readonly #effects: AdmissionEffect[] = [];
  #applying = false;
  #nextWorker = 1;
  #nextOp = 1;
  /** Intake is sealed: `open` and `submit` refuse at once. Set synchronously by `close`. */
  #sealed = false;
  #closed = false; // The timer stops. Set after every job ended.
  #closing: Promise<SupervisorCloseReport> | null = null;
  #shutdown = false; // Jobs that end now report `shutdown`.
  /** Sessions in `closeSession`, with its result. Their `open` and `submit` refuse meanwhile. */
  readonly #closingSessions = new Map<number, Promise<SessionResult<void>>>();
  /** Sessions that residency may still know: shutdown closes each through its handoff. */
  readonly #known = new Set<number>();
  /** Residency transitions in flight (sweep, eviction, loss report). Shutdown joins them. */
  readonly #transitions = new Transitions();
  /** Activations in flight: shutdown waits for them, then closes their sessions too. */
  readonly #opening = new Set<Promise<unknown>>();
  #sweeping = false;
  #lastSweepMs: number;
  #cancelTick: (() => void) | null = null;

  private constructor(options: SupervisorOptions, limits: SupervisorLimits) {
    this.limits = limits;
    this.#executor = options.executor;
    this.#measureWorkbookOpen = options.measureWorkbookOpen === true;
    this.#clock = options.clock;
    this.#onIntakeOpen = options.onIntakeOpen;
    this.#telemetry = new SupervisorTelemetry(options.onEvent);
    const known = (session: number) => this.#residency.inspect(session) !== null;
    const ledger = new StorageLedger(options.store, limits.residency.ioChunkBytes);
    this.#writers =
      options.sessionFormat === 'editable' ? new WriterStorage(ledger, limits) : undefined;
    this.#workbooks = new WorkbookSessions(options, limits, this.#telemetry, known, this.#writers);
    this.#admission = new AdmissionController({
      clock: { nowMs: () => options.clock.now() },
      limits: limits.admission,
      // One operation runs per worker: admission keeps waiting work queued until the slot is
      // free, and a ready edit preempts a running calculation.
      exclusiveWorker: true,
    });
    this.#residency = new ResidencyManager({
      profile: limits.residency,
      ledger,
      hooks: this.#hooks(options.handoff),
      now: () => Math.floor(options.clock.now()),
      // Host callbacks run after the manager returns, so they can call back into the supervisor.
      onEvent: deferredSink(options.onResidencyEvent, () =>
        this.#telemetry.add('observerFailures')
      ),
    });
    if (this.#writers)
      this.#edits = new WriterCoordinator({
        residency: this.#residency,
        transitions: this.#transitions,
        storage: this.#writers,
        sealed: () => this.#sealed,
        closing: (s) => this.#closingSessions.has(s),
        busy: (s) => [...this.#jobs.values()].some((j) => j.session === s),
        resident: (s) => this.#bySession.get(s),
        retire: (r) => this.#lose(r, 'terminate'),
        discard: (r) => this.#lose(r, 'discard'),
        maintenance: (r) => this.#maintenanceDeps(r),
        submit: (command, content) => this.#submit(command, content),
        submitSave: (command, intent) => this.#submit(command, intent),
        cancel: (s, id) => this.cancel(s, id),
        clock: this.#clock,
        admission: this.#admission,
      });
    this.#budget = new InFlightBudget();
    this.#reclaim = new ReclaimLedger(
      {
        executor: options.executor,
        residency: this.#residency,
        onReap: () => this.#telemetry.add('reaps'),
        onConfirmed: (workers) => {
          this.#telemetry.add('reclaimConfirmed', workers);
          this.#telemetry.emit({ kind: 'reclaim-confirmed', atMs: this.#clock.now(), workers });
        },
      },
      limits.residency.activeSessions + limits.residency.idleSessions
    );
    this.#lastSweepMs = options.clock.now();
    this.#armTick();
  }

  /** Composes the supervisor. Refuses inconsistent limits or a store with another layout. */
  static create(options: SupervisorOptions): Result<WorkbookSupervisor, ComposeFault> {
    const limits = checkOptions(options);
    if (!limits.ok) return limits;
    return { ok: true, value: new WorkbookSupervisor(options, limits.value) };
  }

  // ---- Sessions ------------------------------------------------------------------------------

  /** Makes a session resident: new, restored from its idle region, or recovered after a loss. */
  async open(request: OpenRequest): Promise<SessionResult<OpenedSession>> {
    if (this.#sealed) return this.#sessionRefusal('closed', 'none');
    const snapshot = snapshotKey(request); // Read once; admission-refused keys get no worker.
    const session = snapshot?.session;
    if (this.#closingSessions.has(session) || this.#edits?.busy(session))
      return this.#sessionRefusal('session-busy', 'none');
    const refused = keyRefusal(this.#admission, snapshot);
    if (refused !== null) return this.#sessionRefusal(refused, 'none');
    const parked = this.#workbooks.park(request, session);
    if (!parked.ok) return this.#sessionRefusal(parked.reason, 'none');
    // The session joins the known set inside the tracked activation, before shutdown reads it.
    const phase = () => this.#residency.inspect(session)?.phase;
    const before = phase();
    const activation = this.#residency.activate(snapshot).then((result) => {
      if (isPositiveId(session) && this.#residency.inspect(session)) this.#known.add(session);
      return result;
    });
    // Residency takes an activation before its first await: a changed phase means this open owns it.
    if (phase() !== before) parked.own();
    this.#opening.add(activation);
    const result = await activation.finally(() => this.#opening.delete(activation));
    const failure = parked.finish(result.ok);
    const aborted = await parked.aborted(result, () => this.closeSession(session));
    if (aborted !== null) return this.#sessionRefusal(aborted.reason, aborted.residency);
    if (!result.ok) return this.#sessionRefusal(failure ?? 'residency', result.reason);
    const opened = this.#workbooks.opened(this.#bySession.get(session), snapshot);
    if (opened === null) return this.#sessionRefusal('residency', 'not-resident');
    return { ok: true, value: { mode: result.value.mode, ...opened } };
  }

  /**
   * Stops the upload and cancels every queued and running job of a session, waits until each
   * ended, and closes the session through a confirmed handoff. Finite: admission deadlines end
   * every job. The seal comes first: a sink callback that submits or opens for it is refused.
   */
  closeSession(session: number): Promise<SessionResult<void>> {
    if (!isPositiveId(session))
      return Promise.resolve(this.#sessionRefusal('session-unknown', 'none'));
    if (this.#sealed) return Promise.resolve(this.#sessionRefusal('closed', 'none'));
    // A second caller, also one from a sink callback of this close, shares the same result.
    const existing = this.#closingSessions.get(session);
    if (existing !== undefined) return existing;
    let settle!: (result: SessionResult<void>) => void;
    const closing = new Promise<SessionResult<void>>((resolve) => {
      settle = resolve;
    });
    this.#closingSessions.set(session, closing);
    this.#workbooks.cancel(session);
    const done = (result: SessionResult<void>): void => {
      this.#closingSessions.delete(session);
      settle(result);
    };
    this.#closeOne(session).then(done, () => done(this.#sessionRefusal('residency', 'none')));
    return closing;
  }

  async #closeOne(session: number): Promise<SessionResult<void>> {
    this.#edits?.cancelSaves(session);
    const pending: Promise<void>[] = [];
    for (const entry of [...this.#jobs.values()]) {
      if (entry.session !== session) continue;
      this.#push(this.#admission.cancel(entry.job).effects);
      pending.push(entry.done);
    }
    this.#apply();
    await Promise.all(pending);
    if (this.#edits) await this.#edits.idle(session);
    const result = await this.#residency.close(session);
    if (result.ok || result.reason === 'unknown-session') this.#forgetSession(session);
    if (!result.ok) return this.#sessionRefusal('residency', result.reason);
    return { ok: true, value: undefined };
  }

  #forgetSession(session: number): void {
    this.#known.delete(session);
    this.#workbooks.release(session);
    this.#reclaim.forgetSession(session);
  }

  // ---- Requests ------------------------------------------------------------------------------

  /**
   * Decides on the command before any body byte is read. The body source stays untouched until
   * the job starts on its worker, and the transport then pulls it under credit.
   */
  submit(input: SupervisorCommand): SubmitResult {
    return this.#submit(input);
  }

  async write(input: WriteRequest): Promise<WriteResult> {
    return this.#edits?.write(input) ?? { ok: false, reason: 'invalid-command' };
  }

  /** Streams one copy of the workbook into an unpublished slot (`save-types.ts`). */
  async save(input: SaveRequest): Promise<SaveResult> {
    return this.#edits?.save(input) ?? { ok: false, reason: 'invalid-command' };
  }

  /** `intent`: a write or save of the writer coordinator, which holds the session and its lease. */
  #submit(input: ScheduledCommand, intent?: string | SaveIntent): SubmitResult {
    this.#telemetry.add('submitted');
    const snapshot = snapshotCommand(input);
    if (this.#sealed) return this.#refuse('closed');
    const plan = commandPlan(snapshot, this.#workbooks, this.limits, intent);
    if (this.#sealed) return this.#refuse('closed');
    if (!plan.ok) return this.#refuse(plan.reason);
    const { command, view, body, replyMaxBytes, stream } = plan;
    if (
      this.#closingSessions.has(command.session) ||
      (!intent && this.#edits?.busy(command.session)) ||
      // A save never joins another save: each one streams into its own slot.
      (stream && [...this.#jobs.values()].some((j) => j.session === command.session && j.stream))
    )
      return this.#refuse('session-busy');
    const resident = this.#bySession.get(command.session);
    if (resident === undefined || resident.state !== 'live') return this.#refuse('not-resident');
    // The request must name the tenant and workbook of the activation, before any lease or
    // admission state: admission learns the workbook owner from the first request it sees.
    if (resident.tenant !== command.tenant || resident.workbook !== command.workbook)
      return this.#refuse('key-mismatch');
    // A read names the current revision of the resident workbook.
    if (view !== null && resident.summary?.revision !== command.revision)
      return this.#refuse('revision-mismatch');
    // The writer holds its own lease through durable commit and confirmation.
    const lease = intent
      ? { ok: true as const, value: null }
      : this.#residency.beginWork(command.session);
    if (!lease.ok) return this.#refuse('work-limit', 'none', lease.reason);
    const admitted = this.#admission.submit(plan.claim(resident));
    if (!admitted.ok) {
      if (lease.value) releaseLease(lease.value, this.#transitions);
      return this.#refuse('admission', admitted.reason);
    }
    const key = `${command.session}:${command.request}`;
    if (admitted.outcome === 'queued') {
      const query = view?.query ?? null;
      const job = { job: admitted.job, resident, body, replyMaxBytes, query, lease: lease.value };
      this.#jobs.set(admitted.job, newJobEntry(command, job, stream));
      this.#requests.set(key, admitted.job);
      this.#telemetry.add('accepted');
    } else {
      // A coalesced or duplicate request joins a live job that already holds a lease.
      if (lease.value) releaseLease(lease.value, this.#transitions);
      const entry = this.#jobs.get(admitted.job);
      if (admitted.outcome === 'coalesced' && entry !== undefined) {
        entry.sinks.set(command.request, command.sink);
        this.#requests.set(key, admitted.job);
      }
      this.#telemetry.add(admitted.outcome === 'coalesced' ? 'coalesced' : 'duplicates');
    }
    this.#push(admitted.effects);
    this.#push(this.#admission.dispatch());
    // Intake ends this submit paused: every resume still queued for the session is obsolete,
    // also one that admission made in this submit (for example after an expiry).
    if (admitted.intake === 'paused') dropResumes(this.#effects, command.session);
    this.#apply();
    return { ok: true, outcome: admitted.outcome, intake: admitted.intake };
  }

  /** Cancels one request's job: a queued job ends now, a running one gets a cancel. */
  cancel(session: number, request: number): boolean {
    const job = this.#requests.get(`${session}:${request}`);
    if (job === undefined) return false;
    const result = this.#admission.cancel(job);
    this.#push(result.effects);
    this.#apply();
    return result.known;
  }

  // ---- Timer -----------------------------------------------------------------------------------

  /**
   * Applies deadlines, samples memory and progress from outside readings, recycles a worker
   * under pressure, sweeps residency and confirms held reclamations. The supervisor timer calls
   * it every `tickMs`. Enforcement never depends on telemetry.
   */
  tick(): void {
    if (this.#closed && this.#byWorker.size === 0) return;
    for (const resident of this.#byWorker.values()) this.#sample(resident);
    this.#push(this.#admission.tick());
    this.#push(this.#admission.dispatch());
    this.#apply();
    const now = this.#clock.now();
    if (now - this.#lastSweepMs >= this.limits.own.sweepMs) {
      this.#lastSweepMs = now;
      this.#sweep();
      this.#reclaim.reap();
    }
  }

  #armTick(): void {
    this.#cancelTick = this.#clock.schedule(this.limits.own.tickMs, () => {
      this.#cancelTick = null;
      if (this.#closed) return;
      this.tick();
      this.#armTick();
    });
  }

  #sample(resident: Resident): void {
    if (resident.stalled) this.#lose(resident, 'terminate');
    if (!resident.registered || resident.state !== 'live') return;
    const record = resident.handle.record;
    if (this.#observe(resident, record)) this.#telemetry.add('memorySamples');
    else this.#telemetry.add('memoryUnsampled');
    const active = resident.runner?.active;
    if (active !== null && active !== undefined && active.job > 0) {
      const progress = this.#admission.progress(active.job, resident.worker, {
        phase: progressPhase(record, active.command),
        // Without a reading the attempt keeps its last charge: admission only raises it.
        cpuMicros: record.operationCpuMicros ?? 0,
      });
      if (progress.known) this.#push(progress.effects);
    }
    if (
      record.pressure === 'recycle-soon' &&
      !resident.evicting &&
      resident.runner?.active === null &&
      resident.runner.waiting === 0 &&
      ![...this.#jobs.values()].some((j) => j.resident === resident)
    ) {
      if (this.#sealed) return;
      resident.evicting = true;
      this.#telemetry.add('pressureRecycles');
      void this.#transitions.track(this.#residency.evict(resident.session)).finally(() => {
        resident.evicting = false;
      });
    }
  }

  /**
   * Feeds one outside memory reading to admission. A missing heap is counted, never zero. `after`:
   * the reading must be newer than this ordinal too (one taken during a load does not count).
   */
  #observe(resident: Resident, record: ResidentRecord, after: number | null = null): boolean {
    const reading = memoryReading(record, Math.max(resident.sampleMark ?? 0, after ?? 0));
    if (reading === null) return false;
    resident.sampleMark = sampleMark(record);
    if (reading.heapBytes === undefined) this.#telemetry.add('heapMissing');
    return this.#admission.observeMemory(resident.worker, reading);
  }

  #sweep(): void {
    if (this.#sweeping || this.#sealed) return;
    this.#sweeping = true;
    void this.#transitions.track(this.#residency.sweep()).finally(() => {
      this.#sweeping = false;
      // Sessions that expired leave the known set, so it stays bounded by residency.
      for (const session of this.#known) {
        if (this.#residency.inspect(session) === null) this.#forgetSession(session);
      }
    });
  }

  // ---- Effects --------------------------------------------------------------------------------

  #push(effects: readonly AdmissionEffect[]): void {
    for (const effect of effects) this.#effects.push(effect);
  }

  /** Executes admission effects in order. Effects that an effect produces run after it. */
  #apply(): void {
    if (this.#applying) return;
    this.#applying = true;
    try {
      for (let effect = this.#effects.shift(); effect; effect = this.#effects.shift()) {
        switch (effect.kind) {
          case 'start':
            this.#start(effect);
            break;
          case 'cancel': {
            if (effect.reason === 'preempted') {
              this.#telemetry.add('preemptions');
              this.#telemetry.emit({ kind: 'preempted', atMs: this.#clock.now(), job: effect.job });
            }
            const entry = this.#jobs.get(effect.job);
            if (entry?.ticket) {
              this.#telemetry.add('cancelsSent');
              entry.ticket.cancel();
            }
            break;
          }
          case 'terminate': {
            const resident = this.#byWorker.get(effect.worker);
            this.#telemetry.add('terminates');
            if (resident !== undefined) this.#lose(resident, 'terminate');
            break;
          }
          case 'ended':
            this.#ended(effect);
            break;
          case 'resume-intake':
            // A session that lost its worker, closes or shuts down does not take edits again.
            if (this.#sealed || this.#closingSessions.has(effect.session)) break;
            if (!servesWork(this.#bySession.get(effect.session))) break;
            try {
              this.#onIntakeOpen?.(effect.session);
            } catch {
              this.#telemetry.add('observerFailures');
            }
            break;
        }
      }
    } finally {
      this.#applying = false;
    }
  }

  #start(effect: Extract<AdmissionEffect, { kind: 'start' }>): void {
    const entry = this.#jobs.get(effect.job);
    const resident = entry?.resident;
    const runner = resident?.runner;
    if (entry === undefined || resident === undefined || !runner || resident.state !== 'live') {
      this.#push(
        this.#admission.finish(effect.job, effect.worker, { outcome: 'failed', cpuMicros: 0 })
          .effects
      );
      return;
    }
    this.#telemetry.add('starts');
    resident.lastRevision = resident.summary?.revision ?? effect.revision;
    // One operation per worker. Admission starts a job only when the worker's slot is free, and
    // preempts a running calculation for a ready edit. A maintenance operation can still hold
    // the slot: the start then waits for it in the runner.
    if (runner.active !== null) this.#telemetry.add('startsWaited');
    const stopped = () => this.#sealed || stopQueued(this.#effects, effect.job, resident.worker);
    const runs = () => !stopped() && resident.state === 'live' && !entry.ended;
    const ticket = runner.enqueue({
      command: entry.kind,
      job: effect.job,
      attempt: effect.attempt,
      revision: effect.revision,
      replyMaxBytes: entry.replyMaxBytes,
      ...(entry.body === undefined ? {} : { body: entry.body }),
      cpuRemainingMicros: effect.cpuRemainingMicros,
      elapsedRemainingMs: Math.max(0, Math.floor(effect.deadlineMs - this.#clock.now())),
      deadlineMs: effect.deadlineMs,
      lane: effect.queue === 'edit' ? 'edit' : 'job',
      gate: executionGate(entry.check, runs),
      // A save streams into its slot before the end. Other replies come back held: see `#ended`.
      onReply: entry.stream ?? ((_reply, replyBody) => replyBody.discard()),
    });
    if (ticket === undefined) {
      this.#push(
        this.#admission.finish(effect.job, effect.worker, { outcome: 'failed', cpuMicros: 0 })
          .effects
      );
      return;
    }
    entry.ticket = ticket;
    void ticket.done.then((result) => this.#operationEnded(entry, result));
  }

  #operationEnded(entry: JobEntry, raw: OperationResult): void {
    const result = this.#workbooks.check(entry, raw);
    const resident = entry.resident;
    entry.op = result.op;
    entry.opSettled = true;
    if (result.held !== null) {
      this.#telemetry.add('repliesHeld');
      entry.held = result.held;
      // A job that admission already ended (for example at its cancel deadline) shows no reply.
      if (entry.ended) releaseReply(entry, 'cancelled', this.#telemetry);
    }
    if (result.beginRefusal !== null) this.#telemetry.add('beginRefused');
    emitOperation(this.#telemetry, this.#clock, resident.worker, entry.job, entry.kind, result);
    switch (result.end) {
      case 'killed':
      case 'worker-lost':
        // The loss path ends the job with the attribution that isolation proved.
        this.#lose(resident, 'lost');
        break;
      default:
        this.#push(
          this.#admission.finish(entry.job, resident.worker, finishReport(result)).effects
        );
    }
    this.#push(this.#admission.dispatch());
    this.#apply();
    this.#forget(entry);
  }

  #ended(effect: Extract<AdmissionEffect, { kind: 'ended' }>): void {
    const entry = this.#jobs.get(effect.job);
    if (entry === undefined) return;
    this.#jobs.delete(effect.job);
    entry.ended = true;
    if (entry.lease !== null) releaseLease(entry.lease, this.#transitions);
    entry.lease = null;
    // A job that ended before its operation began never begins.
    entry.ticket?.cancel();
    const shutdown = this.#shutdown || entry.shutdown;
    releaseReply(entry, effect.cause, this.#telemetry);
    for (const request of effect.requests) {
      const key = `${entry.session}:${request}`;
      if (this.#requests.get(key) === entry.job) this.#requests.delete(key);
      const sink = entry.sinks.get(request);
      if (sink === undefined) continue;
      const { cause, cancelReason, invalidationsRetained } = effect;
      const end = { cause, invalidationsRetained, shutdown, ...(cancelReason && { cancelReason }) };
      callSink(this.#telemetry, () => sink.ended(end));
    }
    entry.sinks.clear();
    this.#telemetry.add('jobsEnded');
    this.#telemetry.emit({
      kind: 'job-ended',
      atMs: this.#clock.now(),
      job: effect.job,
      cause: effect.cause,
      contributors: effect.requests.length,
      shutdown,
    });
    this.#forget(entry);
    entry.resolveDone();
  }

  /** Frees the executor ledger entry once the job is terminal and no operation is in flight. */
  #forget(entry: JobEntry): void {
    if (entry.forgotten || !entry.ended) return;
    if (entry.ticket !== null && !entry.opSettled) return;
    entry.forgotten = true;
    if (entry.op > 0) this.#executor.forgetJob(entry.op);
  }

  // ---- Workers --------------------------------------------------------------------------------

  /**
   * Stops a worker that the supervisor no longer trusts. The outcome path does the rest. While a
   * cancellation waits in the executor, no close is sent (see `Resident.stalled`).
   */
  #lose(resident: Resident, cause: RetireCause): void {
    if (resident.state === 'gone' || (resident.state === 'retiring' && !resident.stalled)) return;
    const verdict = resident.handle.enforceCancel();
    resident.stalled = verdict === 'pending';
    if (resident.state !== 'retiring') {
      resident.state = 'retiring';
      resident.cause ??= cause;
      if (resident.registered) this.#admission.drainWorker(resident.worker);
    }
    if (verdict !== 'none') return;
    resident.closeConnection();
    void resident.handle.close();
  }

  /** Runs once per worker, after the executor reports its exit. */
  #settleWorker(resident: Resident, outcome: ResidentOutcome): void {
    if (resident.state === 'gone') return;
    const launching = resident.inLaunch;
    resident.state = 'gone';
    resident.runner?.fail();
    resident.closeConnection();
    const limit = limitOf(outcome);
    // A closed link is a symptom. An exit that the supervisor did not request is a loss.
    const attribution = outcome.record.attribution;
    const unrequested = outcome.kind === 'exited' && attribution !== 'closed';
    // A planned discard ends with the requested close and a verified cleanup. Any other end is a
    // loss: a crash, a limit or a cancellation deadline during the stop is never planned.
    const planned =
      resident.cause === 'discard' && attribution === 'closed' && outcome.cleanup === 'verified';
    const cause: RetireCause =
      (resident.cause === 'connection-closed' && unrequested) ||
      (resident.cause === 'discard' && !planned)
        ? 'lost'
        : (resident.cause ??
          (resident.exitRequested ? 'close' : launching ? 'launch-failed' : 'lost'));
    // Residency and the maps change first, so a sink that reacts to the end of its job (for
    // example by reopening the session) sees the loss. Sinks run last, from `#apply`.
    if (this.#bySession.get(resident.session) === resident)
      this.#bySession.delete(resident.session);
    this.#byWorker.delete(resident.worker);
    const reclaimed = outcome.cleanup === 'verified';
    const { worker, session, launch } = resident;
    this.#reclaim.settled(worker, session, launch, reclaimed, !launching);
    // A requested exit or a failed launch reports through its hook, except a crash in the launch:
    // a loss of the revision, or of the first load until its open ends. The phase changes at once.
    if (!resident.exitRequested && (!launching || unrequested)) {
      this.#workbooks.firstLoadFailed(session);
      // The writer holds the session lease while the journal settles a durable revision.
      const report = () =>
        this.#residency.reportWorkerLost(session, {
          launch,
          reclaimed,
          revision: resident.lastRevision,
          planned,
        });
      resident.detached = this.#transitions.track(
        resident.pendingSync ? resident.pendingSync.then(report) : report()
      );
    }
    if (resident.registered) {
      const busy = [...this.#jobs.values()].some((j) => j.resident === resident);
      const retired =
        (resident.exitRequested || planned) &&
        !busy &&
        this.#admission.retireWorker(resident.worker).ok;
      if (!retired) this.#push(this.#admission.workerLost(resident.worker, limit).effects);
      resident.registered = false;
    }
    this.#apply();
    this.#telemetry.emit(retiredEvent(this.#clock.now(), resident.worker, cause, outcome, limit));
  }

  #hooks(handoff: SupervisorOptions['handoff']): ResidencyHooks {
    return {
      launch: (context) => this.#launch(context),
      checkpoint: (context) => this.#checkpoint(context),
      exit: (context) => this.#exit(context),
      handoff: sessionHandoff(handoff, this.#writers),
    };
  }

  async #launch(context: LaunchContext): Promise<LaunchOutcome> {
    const stored = this.#sealed ? null : await this.#workbooks.stage(context); // Input first.
    if (stored === null) return { kind: 'failed', reclaimed: true };
    return this.#reclaim.launch(() => this.#launchWorker(context, stored));
  }

  async #launchWorker(context: LaunchContext, stored: Staged): Promise<LaunchOutcome> {
    if (!this.#workbooks.admit(context.session) || this.#sealed)
      return { kind: 'failed', reclaimed: true };
    this.#reclaim.launched(context.session, context.launch);
    this.#telemetry.add('launches');
    const started = this.#executor.startResident({ mode: this.limits.own.capsuleMode });
    if (!started.ok) {
      this.#telemetry.add('launchRefused');
      return { kind: 'failed', reclaimed: true };
    }
    const handle = started.value;
    const resident = newResident(this.#nextWorker++, context, handle);
    // The staged journal can be newer than the original upload checkpoint.
    if (stored !== 'opaque') resident.lastRevision = stored.revision;
    this.#bySession.set(context.session, resident);
    this.#byWorker.set(resident.worker, resident);
    this.#telemetry.residents(this.#byWorker.size);
    void handle.outcome.then((outcome) => this.#settleWorker(resident, outcome));
    const failed = async (overBudget = false): Promise<LaunchOutcome> => {
      resident.cause ??= 'launch-failed';
      resident.closeConnection();
      const outcome = await handle.close();
      this.#settleWorker(resident, outcome);
      return { kind: 'failed', reclaimed: outcome.cleanup === 'verified', overBudget };
    };
    const ready = await handle.ready;
    if (!ready.ok || resident.state !== 'launching') return failed();
    // Only the executor makes a proof object, and each one is used once.
    const proof = ready.value;
    if (!isExecutorProof(proof) || this.#proofs.has(proof)) {
      this.#telemetry.add(isExecutorProof(proof) ? 'proofReused' : 'proofRejected');
      return { kind: 'launched', isolationVerified: false };
    }
    this.#proofs.add(proof);
    const registered = this.#admission.registerWorker(resident.worker, proof);
    if (!registered.ok) return failed();
    resident.registered = true;
    if (!registered.acceptsUntrusted) {
      this.#telemetry.add('proofRejected');
      return { kind: 'launched', isolationVerified: false };
    }
    // Memory: a fresh outside reading before the resident reservation, and after a load.
    const fresh = (after: number | null = null) =>
      firstSample(this.#clock, this.limits.own, () =>
        resident.state === 'launching' ? this.#observe(resident, handle.record, after) : null
      );
    if (!(await fresh())) return failed();
    const reserved = this.#admission.reserveResident(
      resident.worker,
      context.session,
      this.limits.own.residentReserveBytes,
      'untrusted'
    );
    if (!reserved.ok) return failed();
    const opened = openWorkerLink(handle, {
      measureWorkbookOpen: this.#measureWorkbookOpen,
      limits: this.limits,
      budget: this.#budget,
      clock: this.#clock,
      nextOp: () => this.#nextOp++,
      onLost: () => this.#lose(resident, 'connection-closed'),
      onBegan: (ticket, op, waitMs) =>
        this.#telemetry.emit(beganEvent(this.#clock.now(), resident.worker, ticket, op, waitMs)),
    });
    if (opened === null) return failed();
    resident.closeConnection = opened.close;
    resident.runner = opened.runner;
    // Open and restore run inside the hook. An opaque new session loads nothing: its reservation
    // stays unconfirmed.
    const load = await this.#workbooks.load(
      resident,
      stored,
      this.#maintenanceDeps(resident),
      context
    );
    if (load === 'failed' || load === 'over-budget') return failed(load === 'over-budget');
    const loaded = load === 'loaded';
    // A load counts only in a reading newer than the last one when it ended.
    if (loaded) {
      const afterLoad = sampleMark(handle.record, true);
      if (afterLoad === null || !(await fresh(afterLoad))) return failed();
    }
    if (loaded) this.#admission.confirmResident(resident.worker, context.session);
    if (resident.state !== 'launching') return failed();
    resident.state = 'live';
    resident.inLaunch = false;
    this.#telemetry.emit({
      kind: 'worker-ready',
      atMs: this.#clock.now(),
      worker: resident.worker,
    });
    return { kind: 'launched', isolationVerified: true };
  }

  #maintenanceDeps(resident: Resident) {
    return maintenanceDeps(resident, this.limits, (command, result) => {
      this.#telemetry.add('maintenanceOps');
      emitOperation(this.#telemetry, this.#clock, resident.worker, 0, command, result);
      if (result.op > 0) this.#executor.forgetJob(result.op);
      if (result.end === 'killed' || result.end === 'worker-lost') this.#lose(resident, 'lost');
    });
  }

  async #checkpoint(context: CheckpointContext): Promise<CheckpointOutcome> {
    const resident = this.#bySession.get(context.session);
    if (resident === undefined || resident.state !== 'live' || resident.runner === null) {
      this.#telemetry.add('checkpointsFailed');
      return { kind: 'failed' };
    }
    const outcome =
      (this.#writers
        ? await this.#writers.checkpoint(context)
        : this.#workbooks.checkpoint(resident)) ??
      (await maintenance.checkpoint(this.#maintenanceDeps(resident), context));
    this.#telemetry.add(outcome.kind === 'durable' ? 'checkpointsDurable' : 'checkpointsFailed');
    return outcome;
  }

  async #exit(context: ExitContext): Promise<ExitOutcome> {
    const resident = this.#bySession.get(context.session);
    if (resident === undefined || resident.launch !== context.launch) {
      // The worker of this launch already settled, for example lost during a handoff.
      const verified = this.#reclaim.verified(context.session, context.launch);
      return verified ? { kind: 'reclaimed' } : { kind: 'unconfirmed' };
    }
    resident.exitRequested = true;
    resident.cause ??= context.reason;
    if (resident.state !== 'gone') {
      resident.state = 'retiring';
      if (resident.registered) this.#admission.drainWorker(resident.worker);
      resident.closeConnection();
    }
    const outcome = await stopWorker(resident);
    this.#settleWorker(resident, outcome);
    return outcome.cleanup === 'verified' ? { kind: 'reclaimed' } : { kind: 'unconfirmed' };
  }

  // ---- Observation and close ------------------------------------------------------------------

  counters(): SupervisorCounters {
    return {
      supervisor: this.#telemetry.snapshot({
        residents: this.#byWorker.size,
        activeOperations: activeOperations(this.#byWorker.values()),
        jobs: this.#jobs.size,
        unconfirmedReclaims: this.#reclaim.held,
      }),
      admission: this.#admission.counters(),
      residency: this.#residency.counters(),
      transport: this.#budget.counters(),
    };
  }

  /** True only when no open, upload, close or residency state of the session stays. */
  isReleased(session: number): boolean {
    if (!isPositiveId(session) || this.#closingSessions.has(session)) return false;
    return !this.#workbooks.holds(session) && this.#residency.inspect(session) === null;
  }

  /** Trusted and synchronous. True only when nothing here can affect the owner: `forgetOwner`. */
  ownerForgotten(owner: { readonly tenant: number; readonly workbook?: number }): boolean {
    return forgetOwner(owner, this.#bySession, this.#workbooks, this.#residency, this.#admission);
  }

  /** Ended admission records, without identifiers. */
  records(): ReturnType<AdmissionController['records']> {
    return this.#admission.records();
  }

  /**
   * Shuts down. Seals intake at once and publishes one shared report before any callback runs.
   * Cancels every job and waits for each end (bounded by the cancel acknowledgement and admission
   * deadlines that the timer still applies), joins every session close in flight, then closes
   * every session that residency knows through its handoff: resident, stored and detached. A
   * session whose handoff is refused keeps its durable state; its worker stops and the loss
   * report releases its slot. The report names what residency still holds.
   */
  close(): Promise<SupervisorCloseReport> {
    if (this.#closing === null) {
      this.#sealed = true;
      this.#workbooks.cancelAll();
      this.#closing = Promise.resolve().then(() => this.#shutdownAll());
    }
    return this.#closing;
  }

  async #shutdownAll(): Promise<SupervisorCloseReport> {
    this.#shutdown = true;
    this.#edits?.cancelSaves();
    const jobs = [...this.#jobs.values()];
    for (const entry of jobs) {
      entry.shutdown = true;
      this.#push(this.#admission.cancel(entry.job).effects);
    }
    this.#apply();
    await Promise.all(jobs.map((entry) => entry.done));
    if (this.#edits) await this.#edits.idle();
    await Promise.all(this.#closingSessions.values());
    // Activations, expiry, evictions and loss reports in flight end first: a launch that began
    // before the seal finishes, a later one fails. Their sessions then close with the others.
    while (this.#opening.size + this.#transitions.size > 0)
      await Promise.allSettled([...this.#opening, ...this.#transitions.pending()]);
    const residents = this.#byWorker.size;
    const sessions = new Set(this.#known);
    for (const resident of this.#byWorker.values()) sessions.add(resident.session);
    const closed = await Promise.all([...sessions].map((s) => this.#closeForShutdown(s)));
    // Workers that a launch still held settle through their own hooks.
    const tick = this.limits.own.tickMs;
    await this.#reclaim.idle(() => new Promise<void>((r) => void this.#clock.schedule(tick, r)));
    this.#closed = true;
    this.#cancelTick?.();
    this.#cancelTick = null;
    const residency = this.#residency.counters();
    return {
      residents,
      jobsCancelled: jobs.length,
      unverifiedCleanups: this.#reclaim.held,
      sessionsRetained: closed.filter((ok) => !ok).length,
      retainedStorageBytes: residency.storage.chargedBytes,
      heldSlots: residency.residentWorkers,
    };
  }

  /** Closes one session for shutdown. Returns false when residency keeps its durable state. */
  async #closeForShutdown(session: number): Promise<boolean> {
    const before = this.#bySession.get(session);
    if (before !== undefined) before.cause ??= 'shutdown';
    const result = await this.#residency.close(session);
    const gone = result.ok || result.reason === 'unknown-session';
    if (gone) this.#forgetSession(session);
    // Residency kept the session (handoff refused, or busy). A worker that still runs stops; the
    // loss report releases its residency slot and keeps the session's durable state.
    const resident = this.#bySession.get(session);
    if (resident !== undefined && resident.state !== 'gone') {
      resident.cause ??= 'shutdown';
      resident.state = 'retiring';
      if (resident.registered) this.#admission.drainWorker(resident.worker);
      resident.closeConnection();
      this.#settleWorker(resident, await stopWorker(resident));
    }
    return gone;
  }

  #refuse(...args: RefusalArgs): SubmitResult {
    return refusal(this.#telemetry, this.#clock.now(), ...args);
  }

  #sessionRefusal(reason: SupervisorRefusal, residency: ResidencyReason | 'none') {
    refusal(this.#telemetry, this.#clock.now(), reason, 'none', residency);
    return { ok: false, reason, residency } as const;
  }
}
