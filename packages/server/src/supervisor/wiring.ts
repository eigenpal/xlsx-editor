/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Worker wiring of the supervisor: the record of a new resident worker, the transport
 * connection and operation runner over its gate link, and the operation-ended event. Pure
 * construction: the supervisor owns every state change.
 */
import type { EndCause, RefusalReason } from '../admission/codes';
import type { AdmissionController } from '../admission/controller';
import type { AdmissionEffect, FinishReport } from '../admission/controller-types';
import type { HandoffContext, HandoffOutcome, LaunchContext } from '../residency/hooks';
import type { Lease } from '../residency/manager';
import type { ResidencyReason } from '../residency/types';
import type { InFlightBudget } from '../transport/budget';
import type { TransportClock } from '../transport/clock';
import { createTransportConnection } from '../transport/connection';
import { isPositiveId, type CommandKind, type RetireCause, type SupervisorRefusal } from './codes';
import type { ResidentOutcome, ResidentWorkerPort } from './executor-port';
import type { SupervisorLimits, SupervisorOwnLimits } from './limits';
import type { MaintenanceDeps } from './maintenance';
import { validateCommandMetadata } from './metadata';
import { type OperationResult, OperationRunner, type OperationTicket } from './runner';
import type { CellArea, ViewQuery } from '../workbook/protocol';
import {
  type CommandSink,
  type JobEntry,
  type Resident,
  type SessionKeyInput,
  type ScheduledCommand,
  type SubmitResult,
  chargedCpuMicros,
} from './supervisor-types';
import type { SupervisorEvent, SupervisorTelemetry } from './telemetry';

/** The record of a worker that the executor just started for a residency launch. */
export function newResident(
  worker: number,
  context: LaunchContext,
  handle: ResidentWorkerPort
): Resident {
  return {
    worker,
    session: context.session,
    tenant: context.tenant,
    workbook: context.workbook,
    launch: context.launch,
    handle,
    runner: null,
    closeConnection: () => undefined,
    state: 'launching',
    inLaunch: true,
    sampleMark: null,
    registered: false,
    exitRequested: false,
    stalled: false,
    cause: null,
    // The revision that this launch loads: a loss during the load counts for it.
    lastRevision: context.checkpoint?.revision ?? 0,
    evicting: false,
    snapshot: null,
    summary: null,
    outcome: handle.outcome,
  };
}

export interface WorkerLinkDeps {
  readonly measureWorkbookOpen?: boolean;
  readonly limits: SupervisorLimits;
  readonly budget: InFlightBudget;
  readonly clock: TransportClock;
  readonly nextOp: () => number;
  /** The link closed for a reason other than a local close. */
  readonly onLost: () => void;
  readonly onBegan: (ticket: OperationTicket, op: number, waitMs: number) => void;
}

/**
 * Opens the transport connection over the worker's gate link and its one operation runner.
 * Returns null when the executor gives no link or the transport refuses the connection.
 */
export function openWorkerLink(
  handle: ResidentWorkerPort,
  deps: WorkerLinkDeps
): { readonly runner: OperationRunner; readonly close: () => void } | null {
  const link = handle.transportLink();
  if (link === null) return null;
  const connection = createTransportConnection({
    role: 'initiator',
    link,
    limits: deps.limits.transport,
    budget: deps.budget,
    clock: deps.clock,
    validateMetadata: validateCommandMetadata,
    onClose: (close) => {
      if (close.reason !== 'local-close') deps.onLost();
    },
  });
  if (!connection.ok) return null;
  const runner = new OperationRunner({
    handle,
    connection: connection.value,
    clock: deps.clock,
    nextOp: deps.nextOp,
    maxWaiting: deps.limits.own.waitingStarts,
    measureWorkbookOpen: deps.measureWorkbookOpen === true,
    onBegan: deps.onBegan,
  });
  return { runner, close: () => connection.value.close() };
}

/**
 * Waits for a worker to end. A requested close, unless the executor holds a cancellation whose
 * own deadline is still ahead (`stalled`): its watchdog then ends the worker with
 * `cancel-timeout`, and the supervisor timer closes it only if that cancellation is acknowledged.
 */
export function stopWorker(resident: Resident): Promise<ResidentOutcome> {
  return resident.stalled ? resident.handle.outcome : resident.handle.close();
}

/** A queued job entry. Its sink set starts with the first request. */
export function newJobEntry(
  command: ScheduledCommand,
  job: Pick<JobEntry, 'job' | 'resident' | 'body' | 'replyMaxBytes' | 'query' | 'lease'>,
  stream?: JobEntry['stream']
): JobEntry {
  let resolveDone!: () => void;
  const done = new Promise<void>((r) => {
    resolveDone = r;
  });
  return {
    ...job,
    ...(stream === undefined ? {} : { stream }),
    kind: command.kind,
    session: command.session,
    page: null,
    sinks: new Map([[command.request, command.sink]]),
    firstRequest: command.request,
    check: command.checkExecution,
    ticket: null,
    held: null,
    op: 0,
    opSettled: false,
    ended: false,
    forgotten: false,
    shutdown: false,
    done,
    resolveDone,
  };
}

/** The operation-began event. */
export function beganEvent(
  atMs: number,
  worker: number,
  ticket: OperationTicket,
  op: number,
  waitMs: number
): SupervisorEvent {
  const { job, command, attempt } = ticket.request;
  return { kind: 'operation-began', atMs, worker, op, job, command, attempt, waitMs };
}

/** The worker-retired event, from outside readings only. */
export function retiredEvent(
  atMs: number,
  worker: number,
  cause: RetireCause,
  outcome: ResidentOutcome,
  limit: 'none' | 'memory' | 'cpu' | 'elapsed'
): SupervisorEvent {
  const record = outcome.record;
  return {
    kind: 'worker-retired',
    atMs,
    worker,
    cause,
    attribution: outcome.kind === 'refused' ? 'refused' : (record.attribution ?? 'none'),
    cleanup: outcome.cleanup,
    limit,
    pidsEvents: record.pidsMaxEvents,
    peakMemoryBytes: record.workerMemoryPeakBytes,
    cpuMicros: record.residentCpuMicros,
  };
}

/** The operation-ended event. A missing CPU reading stays missing: it is never zero. */
/** Counts the reply bytes of an ended operation and emits its event. */
export function emitOperation(
  telemetry: SupervisorTelemetry,
  clock: TransportClock,
  worker: number,
  job: number,
  command: CommandKind,
  result: OperationResult
): void {
  telemetry.add('replyBytes', result.replyBytes);
  telemetry.emit(operationEnded(clock.now(), worker, job, command, result));
}

export function operationEnded(
  atMs: number,
  worker: number,
  job: number,
  command: CommandKind,
  result: OperationResult
): SupervisorEvent {
  return {
    kind: 'operation-ended',
    atMs,
    worker,
    op: result.op,
    job,
    command,
    end: result.end,
    cpuMicros: result.record?.cpuMicros ?? null,
    elapsedMs: result.record?.elapsedMs ?? null,
    replyBytes: result.replyBytes,
    peakMemoryBytes: result.record?.memoryPeakSampledBytes ?? null,
    memorySampleCount: result.record?.memorySampleCount ?? null,
    memoryPeakAtBeginBytes: result.record?.memoryPeakAtBeginBytes ?? null,
    memoryPeakAtEndBytes: result.record?.memoryPeakAtEndBytes ?? null,
    pageFaults: result.record?.pageFaults ?? null,
    majorPageFaults: result.record?.majorPageFaults ?? null,
  };
}

/**
 * Gives a job's held reply to its first request's sink, once, just before `ended`, and only when
 * admission ended the job as `completed` or `refused`. The caller already removed the job from
 * its table, so no callback can cancel it or flip the decision. Any other end withholds the reply
 * and counts it.
 */
export function releaseReply(
  entry: JobEntry,
  cause: EndCause,
  telemetry: SupervisorTelemetry
): void {
  const held = entry.held;
  entry.held = null;
  if (held === null) return;
  const sink = entry.sinks.get(entry.firstRequest);
  const decided = cause === 'completed' || cause === 'refused';
  if (entry.query !== null) {
    // A view: only the page that passed the check against its query leaves, never raw bytes.
    held.body.discard();
    const page = entry.page;
    entry.page = null;
    if (!decided || page === null || sink?.view === undefined) {
      telemetry.add('repliesWithheld');
      telemetry.add('replyBytesWithheld', held.bytes);
      return;
    }
    telemetry.add('repliesDelivered');
    callSink(telemetry, () => sink.view?.(page));
    return;
  }
  if (!decided || sink?.reply === undefined) {
    held.body.discard();
    telemetry.add('repliesWithheld');
    telemetry.add('replyBytesWithheld', held.bytes);
    return;
  }
  telemetry.add('repliesDelivered');
  const { status, reason, revision } = held.reply;
  callSink(
    telemetry,
    () => sink.reply?.({ status, reason, revision, body: held.body }),
    () => held.body.discard()
  );
}

/**
 * Calls a host sink. Delivery never waits for it. A throw, or a returned promise that rejects,
 * counts once in `sinkFailures` and never escapes as an unhandled rejection.
 */
export function callSink(
  telemetry: SupervisorTelemetry,
  call: () => unknown,
  onFailure: () => void = () => undefined
): void {
  const failed = (): void => {
    telemetry.add('sinkFailures');
    try {
      onFailure();
    } catch {
      // The cleanup of a failed delivery has no other reader.
    }
  };
  let result: unknown;
  try {
    result = call();
  } catch {
    failed();
    return;
  }
  if (result !== null && (typeof result === 'object' || typeof result === 'function'))
    void Promise.resolve(result).then(undefined, failed);
}

/**
 * The admission report of an operation that ended without a loss (the loss path ends the others).
 * One that never began ends `cancelled`, or `failed` after a begin refusal, and says so.
 */
export function finishReport(result: OperationResult): FinishReport {
  const end = result.end === 'killed' || result.end === 'worker-lost' ? 'failed' : result.end;
  if (end !== 'not-started') {
    // Both clocks must leave time. A final executor sample can reach the limit before a tick.
    const { record } = result;
    return {
      outcome: end,
      cpuMicros: chargedCpuMicros(record),
      ...(record && record.elapsedMs >= record.elapsedBudgetMs && { elapsedExhausted: true }),
    };
  }
  const gated = result.beginRefusal === null;
  return { outcome: gated ? 'cancelled' : 'failed', cpuMicros: 0, notStarted: gated };
}

/** An owner of `ownerForgotten`, read once. `null`: not an object of positive ordinals. */
function ownerRef(owner: unknown): OwnerRef | null {
  try {
    if (owner === null || typeof owner !== 'object') return null;
    const { tenant, workbook } = owner as Record<string, unknown>;
    if (!isPositiveId(tenant) || (workbook !== undefined && !isPositiveId(workbook))) return null;
    return workbook === undefined ? { tenant } : { tenant, workbook };
  } catch {
    return null;
  }
}

/**
 * `WorkbookSupervisor.ownerForgotten`: true only when nothing can affect the owner (`workbook`
 * absent: the tenant itself). No resident, no job, no first-load count, no residency record in
 * any phase (so no retained storage or loss count), and nothing in admission, which then drops the
 * owner's ledgers. A bad owner, or a throw while reading it, answers false.
 */
export function forgetOwner(
  owner: unknown,
  residents: ReadonlyMap<number, Resident>,
  workbooks: { holdsOwner(owner: OwnerRef): boolean },
  residency: { holdsOwner(owner: OwnerRef): boolean },
  admission: { ownerForgotten(tenant: number, workbook: number | undefined): boolean }
): boolean {
  const ref = ownerRef(owner);
  if (ref === null) return false;
  const held = (r: Resident) =>
    r.tenant === ref.tenant && (ref.workbook === undefined || r.workbook === ref.workbook);
  // A job holds its resident, and a resident (also a lost one) its residency record.
  for (const resident of residents.values()) if (held(resident)) return false;
  if (workbooks.holdsOwner(ref) || residency.holdsOwner(ref)) return false;
  return admission.ownerForgotten(ref.tenant, ref.workbook);
}

export interface OwnerRef {
  readonly tenant: number;
  /** Absent for the tenant itself. */
  readonly workbook?: number;
}

/** Removes queued resume effects of a session whose intake paused again after them. */
export function dropResumes(effects: AdmissionEffect[], session: number): void {
  for (let i = effects.length - 1; i >= 0; i--) {
    const effect = effects[i];
    if (effect?.kind === 'resume-intake' && effect.session === session) effects.splice(i, 1);
  }
}

/**
 * True when a queued effect stops the job or its worker. A host gate runs while effects apply,
 * so a cancel or a close that it causes waits in the queue: the job must not begin meanwhile.
 */
export function stopQueued(effects: readonly AdmissionEffect[], job: number, worker: number) {
  return effects.some((e) =>
    e.kind === 'terminate'
      ? e.worker === worker
      : (e.kind === 'cancel' || e.kind === 'ended') && e.job === job
  );
}

/** Copies the three key fields once. Residency validates the values. */
export function snapshotKey(key: SessionKeyInput): SessionKeyInput {
  if (key === null || typeof key !== 'object') return key;
  try {
    return { tenant: key.tenant, workbook: key.workbook, session: key.session };
  } catch {
    return KEY_THREW;
  }
}

/** The snapshot of a key whose getter threw: `keyRefusal` answers `invalid-command`. */
const KEY_THREW: SessionKeyInput = Object.freeze({
  tenant: undefined,
  workbook: undefined,
  session: undefined,
}) as unknown as SessionKeyInput;

/**
 * Waits, within `firstSampleMs`, for the first outside memory reading of a new worker. `observe`
 * returns true for a new reading, false for none yet, and null when the launch is over.
 */
export async function firstSample(
  clock: TransportClock,
  own: Pick<SupervisorOwnLimits, 'firstSampleMs' | 'tickMs'>,
  observe: () => boolean | null
): Promise<boolean> {
  const deadline = clock.now() + own.firstSampleMs;
  for (;;) {
    const seen = observe();
    if (seen !== false) return seen === true;
    const left = deadline - clock.now();
    if (left <= 0) return false;
    await new Promise<void>((resolve) => {
      clock.schedule(Math.min(left, own.tickMs), resolve);
    });
  }
}

/** The residency handoff hook. Without a host callback, or when it throws, it refuses. */
export function guardedHandoff(
  handoff: ((context: HandoffContext) => Promise<HandoffOutcome>) | undefined
): (context: HandoffContext) => Promise<HandoffOutcome> {
  return async (context) => {
    if (handoff === undefined) return { kind: 'refused' };
    try {
      return await handoff(context);
    } catch {
      return { kind: 'refused' };
    }
  };
}

/**
 * Reads every field of a client command once, inside a guard. The supervisor checks and uses only
 * this copy, so an object whose fields change (or a getter) cannot pass the checks with one key
 * and reach admission with another, and a getter that throws gives `null` (`invalid-command`).
 * The sink methods and the query fields are read once too: the copy calls only the methods read
 * here. Returns null for a value that is not an object.
 */
export function snapshotCommand(input: ScheduledCommand): ScheduledCommand | null {
  try {
    if (input === null || typeof input !== 'object') return null;
    const { kind, tenant, workbook, session, request, revision, body, query, sink } = input;
    const check: unknown = input.checkExecution;
    if (check !== undefined && typeof check !== 'function') return null;
    const own = snapshotSink(sink);
    if (own === null) return null;
    return Object.freeze({
      kind,
      tenant,
      workbook,
      session,
      request,
      revision,
      ...(body === undefined ? {} : { body }),
      ...(query === undefined ? {} : { query: copyQuery(query) as ViewQuery }),
      sink: own,
      ...(check === undefined ? {} : { checkExecution: check as () => boolean }),
    });
  } catch {
    return null;
  }
}

/** The sink methods, read once. `ended` is required; the others are kept only as functions. */
function snapshotSink(sink: unknown): CommandSink | null {
  if (sink === null || typeof sink !== 'object') return null;
  const { ended, view, reply } = sink as Record<string, unknown>;
  if (typeof ended !== 'function') return null;
  const call =
    (method: unknown) =>
    (value: unknown): unknown =>
      Reflect.apply(method as (value: unknown) => unknown, sink, [value]);
  return Object.freeze({
    ended: call(ended) as CommandSink['ended'],
    ...(typeof view === 'function' ? { view: call(view) as CommandSink['view'] } : {}),
    ...(typeof reply === 'function' ? { reply: call(reply) as CommandSink['reply'] } : {}),
  });
}

function copyArea(area: unknown): unknown {
  if (area === null || typeof area !== 'object') return area;
  const { r0, c0, r1, c1 } = area as CellArea;
  return { r0, c0, r1, c1 };
}

/** A plain copy of a query with each field read once. `isViewQuery` then checks the copy. */
export function copyQuery(query: unknown): unknown {
  if (query === null || typeof query !== 'object') return query;
  const { revision, generation, writerToken, sheet, area, maxCells, after } = query as ViewQuery;
  let cursor: unknown = after;
  if (after !== null && typeof after === 'object') {
    const {
      revision: r,
      generation: g,
      writerToken: t,
      sheet: s,
      area: a,
      row,
      col,
      sequence,
    } = after;
    cursor = {
      revision: r,
      generation: g,
      ...(t === undefined ? {} : { writerToken: t }),
      sheet: s,
      area: copyArea(a),
      row,
      col,
      sequence,
    };
  }
  return {
    revision,
    generation,
    ...(writerToken === undefined ? {} : { writerToken }),
    sheet,
    area: copyArea(area),
    maxCells,
    after: cursor,
  };
}

/**
 * A host gate (`checkExecution`) as a check that fails closed: only a return of `true` allows, a
 * throw denies. `still` then checks the supervisor's own state again, because the gate may have
 * closed, cancelled or shut down meanwhile. `undefined` when the host gave no gate.
 */
export function executionGate(
  check: (() => boolean) | undefined,
  still: () => boolean
): (() => boolean) | undefined {
  if (check === undefined) return undefined;
  return () => gateAllows(check) && still();
}

/**
 * Calls a host gate once and fails closed: only a return of `true` allows, a throw denies. A
 * returned promise denies too, and its rejection is observed, so it never stays unhandled.
 */
export function gateAllows(check: () => boolean): boolean {
  let result: unknown;
  try {
    result = Reflect.apply(check, undefined, []);
    // A thenable (also a promise of another realm) is observed through its own `then`.
    if (result instanceof Promise) Reflect.apply(Promise.prototype.then, result, [null, noop]);
    else if (result !== null && (typeof result === 'object' || typeof result === 'function')) {
      const then: unknown = Reflect.get(result, 'then');
      if (typeof then === 'function') Reflect.apply(then, result, [null, noop]);
    }
  } catch {
    return false;
  }
  return result === true;
}

const noop = (): void => undefined;

/**
 * Delivers host diagnostics after the current call stack, in order. A host callback then never
 * runs inside the residency manager, so it can call back into the supervisor (for example to
 * cancel work) without a reentrant refusal. At most 4096 events wait; more are dropped and
 * counted as observer failures.
 */
export function deferredSink<T>(
  sink: ((event: T) => unknown) | undefined,
  failed: () => void
): (event: T) => void {
  if (sink === undefined) return () => undefined;
  const queue: T[] = [];
  let scheduled = false;
  const flush = (): void => {
    scheduled = false;
    for (let event = queue.shift(); event !== undefined; event = queue.shift()) {
      try {
        const result: unknown = sink(event);
        if (typeof (result as PromiseLike<unknown> | null)?.then === 'function')
          (result as PromiseLike<unknown>).then(undefined, failed);
      } catch {
        failed();
      }
    }
  };
  return (event) => {
    if (queue.length >= 4096) {
      failed();
      return;
    }
    queue.push(event);
    if (!scheduled) {
      scheduled = true;
      queueMicrotask(flush);
    }
  };
}

/** Residency transitions in flight (sweep, eviction, loss report, deferred release). */
export class Transitions {
  readonly #pending = new Set<Promise<unknown>>();

  get size(): number {
    return this.#pending.size;
  }

  pending(): readonly Promise<unknown>[] {
    return [...this.#pending];
  }

  /** Tracks a transition until it settles. The returned promise never rejects. */
  track(transition: Promise<unknown>): Promise<unknown> {
    const tracked = transition.catch(() => undefined);
    this.#pending.add(tracked);
    return tracked.finally(() => this.#pending.delete(tracked));
  }
}

/**
 * Releases a work lease. Residency refuses a release inside its own event delivery; such a lease
 * is released right after it, as a tracked transition that shutdown joins.
 */
export function releaseLease(lease: Lease, transitions: Transitions): void {
  const released = lease.release();
  if (!released.ok && released.reason === 'reentrant')
    void transitions.track(Promise.resolve().then(() => lease.release()));
}

/**
 * The session refusal for a key that admission would refuse, or null. `key-mismatch`: admission
 * keeps another owner for the session number. `session-expired`: the workbook ledger already
 * expired that session number. A malformed key passes here: residency refuses it.
 */
export function keyRefusal(
  admission: Pick<AdmissionController, 'sessionStatus'>,
  key: SessionKeyInput
): 'invalid-command' | 'key-mismatch' | 'session-expired' | null {
  if (key === KEY_THREW) return 'invalid-command';
  if (key === null || typeof key !== 'object') return null;
  if (!isPositiveId(key.session) || !isPositiveId(key.tenant) || !isPositiveId(key.workbook))
    return null;
  const status = admission.sessionStatus(key.session, key.tenant, key.workbook);
  return status === 'invalid-request'
    ? 'key-mismatch'
    : status === 'request-expired'
      ? 'session-expired'
      : null;
}

/** The dependencies of a maintenance operation (open, checkpoint, restore) on one worker. */
export function maintenanceDeps(
  resident: Resident,
  limits: SupervisorLimits,
  ended: MaintenanceDeps['ended']
): MaintenanceDeps {
  const runner = resident.runner as OperationRunner;
  return { runner, limits, ioChunkBytes: limits.residency.ioChunkBytes, ended };
}

/** The workers that run an operation now. */
export function activeOperations(workers: Iterable<Resident>): number {
  let active = 0;
  for (const resident of workers) if (resident.runner?.active) active++;
  return active;
}

/** Emits one `refused` event and gives the refused answer of a submit. */
export function refusal(
  telemetry: SupervisorTelemetry,
  atMs: number,
  reason: SupervisorRefusal,
  admission: RefusalReason | 'none' = 'none',
  residency: ResidencyReason | 'none' = 'none'
): SubmitResult {
  telemetry.emit({ kind: 'refused', atMs, reason, admission, residency });
  return { ok: false, reason, admission, residency };
}

/** The arguments of `refusal` after the telemetry and the time. */
export type RefusalArgs =
  Parameters<typeof refusal> extends [unknown, unknown, ...infer R] ? R : never;
