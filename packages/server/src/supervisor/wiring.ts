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
import type { EndCause } from '../admission/codes';
import type { AdmissionController } from '../admission/controller';
import type { AdmissionEffect } from '../admission/controller-types';
import type { HandoffContext, HandoffOutcome, LaunchContext } from '../residency/hooks';
import type { Lease } from '../residency/manager';
import type { InFlightBudget } from '../transport/budget';
import type { TransportClock } from '../transport/clock';
import { createTransportConnection } from '../transport/connection';
import { isPositiveId, type CommandKind, type RetireCause } from './codes';
import type { ResidentOutcome, ResidentWorkerPort } from './executor-port';
import type { SupervisorLimits, SupervisorOwnLimits } from './limits';
import { validateCommandMetadata } from './metadata';
import { type OperationResult, OperationRunner, type OperationTicket } from './runner';
import type { JobEntry, Resident, SessionKeyInput, SupervisorCommand } from './supervisor-types';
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
    lastRevision: 0,
    evicting: false,
    outcome: handle.outcome,
  };
}

export interface WorkerLinkDeps {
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

/** The worker-retired event, from outside readings only. */
export function retiredEvent(
  atMs: number,
  worker: number,
  cause: RetireCause,
  outcome: ResidentOutcome,
  limit: 'none' | 'memory' | 'cpu'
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
  if ((cause !== 'completed' && cause !== 'refused') || sink?.reply === undefined) {
    held.body.discard();
    telemetry.add('repliesWithheld');
    telemetry.add('replyBytesWithheld', held.bytes);
    return;
  }
  telemetry.add('repliesDelivered');
  const { status, reason, revision } = held.reply;
  try {
    const pending = sink.reply({ status, reason, revision, body: held.body });
    void Promise.resolve(pending).catch(() => held.body.discard());
  } catch {
    held.body.discard();
    telemetry.add('sinkFailures');
  }
}

/** Removes queued resume effects of a session whose intake paused again after them. */
export function dropResumes(effects: AdmissionEffect[], session: number): void {
  for (let i = effects.length - 1; i >= 0; i--) {
    const effect = effects[i];
    if (effect?.kind === 'resume-intake' && effect.session === session) effects.splice(i, 1);
  }
}

/** Copies the three key fields once. Residency validates the values. */
export function snapshotKey(key: SessionKeyInput): SessionKeyInput {
  if (key === null || typeof key !== 'object') return key;
  return { tenant: key.tenant, workbook: key.workbook, session: key.session };
}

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
 * Reads every field of a client command once. The supervisor checks and uses only this copy, so
 * an object whose fields change (or a getter) cannot pass the checks with one key and reach
 * admission with another. Returns null for a value that is not an object.
 */
export function snapshotCommand(input: SupervisorCommand): SupervisorCommand | null {
  if (input === null || typeof input !== 'object') return null;
  const { kind, tenant, workbook, session, request, revision, body, sink } = input;
  return Object.freeze({
    kind,
    tenant,
    workbook,
    session,
    request,
    revision,
    ...(body === undefined ? {} : { body }),
    sink,
  });
}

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
): 'key-mismatch' | 'session-expired' | null {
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
