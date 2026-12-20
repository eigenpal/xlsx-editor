/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The shapes of the production supervisor: caller-facing commands, sinks and results, and the
 * internal records of one resident worker and one admitted job (design section 6). Records hold
 * run-local ordinals and fixed codes. A sink is held only until its job ends.
 */
import type {
  CancelReason,
  EndCause,
  JobPhase,
  LimitEvent,
  RefusalReason,
} from '../admission/codes';
import type { CheckpointRecord, HandoffContext, HandoffOutcome } from '../residency/hooks';
import type { AdmissionController } from '../admission/controller';
import type { Lease, ResidencyManager } from '../residency/manager';
import type { InFlightBudget } from '../transport/budget';
import type { ResidencyEvent } from '../residency/manager-types';
import type { RegionStore } from '../residency/region-store';
import type { ResidencyReason } from '../residency/types';
import type { TransportClock } from '../transport/clock';
import type { IncomingBody } from '../transport/incoming';
import type { OutgoingBody } from '../transport/outgoing';
import {
  type ClientCommandKind,
  type CommandKind,
  type ReplyReason,
  type ReplyStatus,
  type RetireCause,
  type SupervisorRefusal,
} from './codes';
import type {
  OperationRecord,
  ResidentExecutorPort,
  ResidentOutcome,
  ResidentRecord,
  ResidentWorkerPort,
} from './executor-port';
import type { SupervisorLimitsInput } from './limits';
import type { HeldReply, OperationRunner, OperationTicket } from './runner';
import type { SupervisorCounterSnapshot, SupervisorEvent } from './telemetry';
import type { OpenSummary, ViewPage, ViewQuery, WorkbookInput } from '../workbook/protocol';

/**
 * Receives the outcome of one request. The supervisor never retains a sink after its end.
 *
 * Order and meaning, for every command:
 * - `reply` comes at most once, and only for an operation that the executor decided as completed
 *   (`status` `ok`) or refused by the worker (`status` `refused`). It always comes before `ended`.
 * - A cancelled, expired, preempted, lost or failed operation gets no `reply`, only `ended`. A
 *   cancel that the runner sent in the same turn as the result wins: the sink then sees no reply.
 * - `ended` comes exactly once and is final. Its `cause` is the outcome. A sink acts on a reply's
 *   result only when `ended` reports `completed`.
 */
export interface CommandSink {
  /**
   * The reply of the run. Only the first request of a coalesced run receives the body.
   *
   * The body is a replay from memory, bounded by the request's reply limit: the supervisor read
   * every page before the executor decision and returned the page credit. A slow consumer holds
   * no worker, exchange or credit, and can read the body after `ended`. It should still drain or
   * discard it. An echo reply carries the echoed bytes; a compute reply has no body. The returned
   * promise is not awaited: the operation does not wait for the consumer.
   */
  reply?(reply: {
    readonly status: ReplyStatus;
    readonly reason: ReplyReason;
    readonly revision: number;
    readonly body: IncomingBody;
  }): void | Promise<void>;
  /**
   * The page of a view, checked against its query before release. Only the first request of a
   * coalesced run receives it. A page that fails the check never reaches here: the job ends
   * `failed`. A view gives no `reply` body.
   */
  view?(page: ViewPage): void;
  ended(end: {
    readonly cause: EndCause;
    /**
     * Why admission stopped the job, when it asked: `cpu-budget` or `elapsed-budget` for a budget
     * used up (the final CPU reading included), `client`, `superseded` or `preempted` otherwise.
     * Absent when nothing asked. A durable edit can still end `completed`: `cause` decides.
     */
    readonly cancelReason?: CancelReason;
    readonly invalidationsRetained: boolean;
    /** The supervisor was closing. The job did not fail by itself. */
    readonly shutdown: boolean;
  }): void;
}

/** Only the coordinator can submit a write with its content identity. */
export type ScheduledCommand = SupervisorCommand<ClientCommandKind>;

/**
 * One client request. Budgets and charges, as admission applies them:
 *
 * - Admission counts budgets by queue kind, verified input tag when present, and revision.
 *   Every job at the same input shares the charges (and the quarantine) until one completes.
 * - Elapsed time: an input is charged for each interval in which at least one of its jobs is
 *   live, queued or running. Overlapping jobs share an interval once, and an idle gap costs
 *   nothing. A job gets `jobElapsedMs` minus its input's charge at its begin, so its own queue
 *   wait counts. A job that waits past `queueExpiryMs`, or past the rest of the input budget,
 *   ends as `expired` without a begin.
 * - CPU: the executor gets `jobCpuMicros` minus the CPU already charged to the input. A missing
 *   final CPU reading charges the whole operation budget, and a CPU limit kill the whole job budget.
 * - Retry: a job that did not complete (cancelled, expired, preempted, lost, failed) leaves its
 *   queue wait, run time and CPU charged to the input. A retry at the same input gets only what
 *   is left. A completion clears the charges. A preempted calculation runs again without a retry
 *   token.
 */
export interface SupervisorCommand<
  K extends ClientCommandKind = Exclude<ClientCommandKind, 'write' | 'save' | 'calculate'>,
> {
  readonly kind: K;
  readonly tenant: number;
  readonly workbook: number;
  readonly session: number;
  readonly request: number;
  /** A compute: the edit revision. An echo: its base revision. A view: the query's revision. */
  readonly revision: number;
  /** Echo and private write requests. The transport pulls the body only after the job starts. */
  readonly body?: OutgoingBody;
  /**
   * View only, in a `workbook` or `editable` session. The supervisor checks it, encodes it into the fixed
   * body itself, and gives the sink the checked page through `view`. The revision must equal
   * the current revision, including any confirmed edits.
   */
  readonly query?: ViewQuery;
  readonly sink: CommandSink;
  /**
   * Host only, never sent. Called with no arguments immediately before the operation begins on
   * its worker, at each attempt, also after a wait. Only `true` allows; a throw or any other value
   * denies, and the job ends `cancelled` without a page or reply. Absent: no call.
   */
  readonly checkExecution?: () => boolean;
}

/** `open` of a `workbook` session: a new session needs its input, a known one refuses one. */
export interface OpenRequest extends SessionKeyInput {
  readonly input?: WorkbookInput;
  /**
   * Host disposal for this activation, read once at the call. Already aborted: `aborted` with no
   * slot. During the upload: the upload stops before a worker starts. After a worker started: the
   * activation ends, and the supervisor closes the session before `open` answers `aborted`
   * (`residency` names a refused close). After `open` answered: no effect; use `closeSession`.
   */
  readonly signal?: AbortSignal;
  /**
   * Host only, never sent. Called with no arguments immediately before a worker starts for this
   * activation (new, restore or recover), after any wait. Only `true` allows; a throw or any
   * other value denies: no worker starts and `open` answers `execution-denied`. Absent: no call.
   */
  readonly checkExecution?: () => boolean;
}

export interface OpenedSession {
  readonly mode: 'new' | 'restore' | 'recover' | 'resident';
  /** What the worker read at open, without evaluation. Absent in an `opaque` session. */
  readonly workbook?: OpenSummary;
  /** Stable over eviction and worker loss. A new editable session has a new generation. */
  readonly writerGeneration?: string;
}

export type SubmitResult =
  | {
      readonly ok: true;
      readonly outcome: 'queued' | 'coalesced' | 'duplicate';
      readonly intake: 'open' | 'paused';
    }
  | {
      readonly ok: false;
      readonly reason: SupervisorRefusal;
      readonly admission: RefusalReason | 'none';
      readonly residency: ResidencyReason | 'none';
    };

export type SessionResult<T> =
  | { readonly ok: true; readonly value: T }
  | {
      readonly ok: false;
      readonly reason: SupervisorRefusal;
      readonly residency: ResidencyReason | 'none';
    };

export interface SessionKeyInput {
  readonly tenant: number;
  readonly workbook: number;
  readonly session: number;
}

export interface SupervisorOptions {
  readonly executor: ResidentExecutorPort;
  /** The backing store of the scoped storage regions. Its layout must match the profile. */
  readonly store: RegionStore;
  readonly clock: TransportClock;
  /** Trusted lower limits. */
  readonly limits?: SupervisorLimitsInput;
  /**
   * Confirms that releasing a session's durable state loses no acknowledged edit. Without it,
   * every handoff is refused, so close and expiry keep the storage.
   */
  readonly handoff?: (context: HandoffContext) => Promise<HandoffOutcome>;
  /** The host resumes reading edits for a session whose intake admission reopened. */
  readonly onIntakeOpen?: (session: number) => void;
  readonly onEvent?: (event: SupervisorEvent) => void;
  /**
   * Residency diagnostics, with deferred delivery: each event reaches this callback after the
   * residency call that made it returned, in order, so the callback can call back into the
   * supervisor (for example to cancel work). At most 4096 events wait. A callback that throws or
   * rejects, and an event dropped at that bound, count in `supervisor.events.observerFailures`.
   */
  readonly onResidencyEvent?: (event: ResidencyEvent) => void;
  /**
   * `opaque` (default): a session holds whatever the payload keeps; `view` refuses. `workbook`:
   * a new session opens from a host input that the launch hook stores as checkpoint revision 1,
   * restore and recover reopen that extent, and views read stored values.
   * `editable` adds a durable command journal. Only `write()` can start a change.
   * Recovery replays durable commands before the next view or edit.
   */
  readonly sessionFormat?: 'opaque' | 'workbook' | 'editable';
  /** Collect boundary memory readings for the isolated workbook open study. */
  readonly measureWorkbookOpen?: boolean;
}

export interface SupervisorCounters {
  readonly supervisor: SupervisorCounterSnapshot;
  readonly admission: ReturnType<AdmissionController['counters']>;
  readonly residency: ReturnType<ResidencyManager['counters']>;
  readonly transport: ReturnType<InFlightBudget['counters']>;
}

/**
 * The result of `close()`. Every caller gets the same report. Shutdown waits for activations in
 * flight: a launch that started before the seal finishes, a later one fails, and its session then
 * closes like the others.
 */
export interface SupervisorCloseReport {
  /** Resident workers when the session closes began. */
  readonly residents: number;
  readonly jobsCancelled: number;
  /** Workers whose cleanup was not verified. Their slots stay held until a clean reap. */
  readonly unverifiedCleanups: number;
  /**
   * Sessions that residency keeps: the handoff was refused or failed, or residency refused the
   * close. Their durable state (idle checkpoint or active journal) stays in storage, so no
   * acknowledged edit is lost. The host must hand them off later or keep the store.
   */
  readonly sessionsRetained: number;
  /** Storage that residency still charges after the close, in bytes: the retained sessions. */
  readonly retainedStorageBytes: number;
  /** Worker slots that residency still holds after the close: unverified cleanups. */
  readonly heldSlots: number;
}

export interface Resident {
  /** The run-local worker ordinal. Never a session identity. */
  readonly worker: number;
  readonly session: number;
  /** The tenant and workbook that residency activated this worker for. Every request matches. */
  readonly tenant: number;
  readonly workbook: number;
  /** Opaque identity of the interval between two jobs that can publish calculated values. */
  viewEpoch?: object;
  /** A submitted calculation might publish before the supervisor sees its reply. */
  publicationUnconfirmed?: boolean;
  /** The residency launch number of this worker. Late reports of another launch are stale. */
  readonly launch: number;
  readonly handle: ResidentWorkerPort;
  runner: OperationRunner | null;
  closeConnection: () => void;
  state: 'launching' | 'live' | 'retiring' | 'gone';
  /** The launch hook owns this worker: its outcome reports to residency through the hook. */
  inLaunch: boolean;
  /** The `memorySampleOrdinal` of the last reading passed to admission, or null before one. */
  sampleMark: number | null;
  registered: boolean;
  exitRequested: boolean;
  /**
   * Retiring while the executor holds a cancellation without its acknowledgement, and its own
   * deadline is still ahead. The admission and transport deadlines can pass a timer turn before
   * the executor's. A close then would end the worker as `closed` and hide the `cancel-timeout`
   * kill that isolation owes. So no close is sent: the timer asks `enforceCancel` again, and
   * closes the worker only if the executor holds no cancellation any more.
   */
  stalled: boolean;
  cause: RetireCause | null;
  lastRevision: number;
  /** Settles when the journal has determined which revision survived an in-flight append. */
  pendingSync?: Promise<void>;
  /** Residency completes the loss report before a queued writer may restore. */
  detached?: Promise<unknown>;
  evicting: boolean;
  outcome: Promise<ResidentOutcome> | null;
  /** A `workbook` session: the stored checkpoint that the worker opened, and its summary. */
  snapshot: CheckpointRecord | null;
  writerGeneration?: string;
  inputTag?: string;
  summary: OpenSummary | null;
}

export interface JobEntry {
  readonly job: number;
  readonly kind: ClientCommandKind;
  readonly session: number;
  readonly resident: Resident;
  readonly body: OutgoingBody | undefined;
  readonly replyMaxBytes: number;
  readonly sinks: Map<number, CommandSink>;
  readonly firstRequest: number;
  /** A save streams into its unpublished slot. Other replies stay held until completion. */
  readonly stream?: import('./runner').OperationRequest['onReply'];
  /** The host gate of the first request (`SupervisorCommand.checkExecution`), if any. */
  readonly check: (() => boolean) | undefined;
  lease: Lease | null;
  ticket: OperationTicket | null;
  /** The held reply between the operation end and the admission end. Released once. */
  held: HeldReply | null;
  /** A view: its checked query, and its page once the reply passed the check. */
  readonly query: ViewQuery | null;
  page: ViewPage | null;
  op: number;
  opSettled: boolean;
  ended: boolean;
  forgotten: boolean;
  shutdown: boolean;
  readonly done: Promise<void>;
  resolveDone(): void;
}

/** Scopes from a fixed catalog: only requests with the same scope join one run. */
export const SCOPE: Readonly<Record<ClientCommandKind, number>> = {
  echo: 1,
  compute: 2,
  view: 3,
  write: 4,
  save: 5,
  calculate: 6,
};

/**
 * The limit that admission may charge. Only the outside evidence of the executor counts: an
 * `oom_kill` event for memory, and the per-operation CPU watchdog for CPU. A resident ceiling, an
 * idle expiry or a pids event charges no job limit.
 */
/** The admission phase of a running operation, from the executor record. */
export function progressPhase(record: ResidentRecord, command: CommandKind): JobPhase {
  if (record.operationPhase === 'none') return 'staging';
  if (record.operationPhase === 'finishing') return 'serializing';
  return command === 'compute' || command === 'calculate' ? 'calculating' : 'validating';
}

/**
 * One new outside memory reading for admission, or null when there is none. The executor keeps
 * its last reading when a sample fails, so the value alone does not show a new measurement: only
 * a reading that started after `lastMark` is new. A missing or invalid
 * ordinal fails closed: no reading, so the admission sample ages out. The worker heap is a
 * diagnostic: it is passed only when the worker reported one, never as zero.
 */
export function memoryReading(
  record: ResidentRecord,
  lastMark: number | null
): { readonly measuredBytes: number; readonly heapBytes?: number } | null {
  const measuredBytes = record.sampledMemoryBytes;
  const ordinal = sampleMark(record);
  if (measuredBytes === null || ordinal === null || ordinal <= (lastMark ?? 0)) return null;
  const heap = record.heapReportedBytes;
  return heap === null ? { measuredBytes } : { measuredBytes, heapBytes: heap };
}

/**
 * Use the start number of the latest successful reading. At the end of a load,
 * mark every reading already started, including one still in progress. A sync
 * executor has a single count because its read starts and finishes together.
 */
export function sampleMark(record: ResidentRecord, afterLoad = false): number | null {
  const starts = record.memoryReadsStarted;
  const sampled = record.sampledMemoryReadOrdinal;
  const sync = starts === undefined && sampled === undefined;
  if (!sync && (!Number.isSafeInteger(starts) || starts! < 0)) return null;
  const ordinal: unknown = sync ? record.memorySampleOrdinal : afterLoad ? starts : sampled;
  if (!sync && typeof ordinal === 'number' && ordinal > starts!) return null;
  return typeof ordinal === 'number' && Number.isSafeInteger(ordinal) && ordinal >= 0
    ? ordinal
    : null;
}

/** The CPU to charge for an operation. A missing final reading charges the whole budget. */
export function chargedCpuMicros(record: OperationRecord | null): number {
  if (record === null) return 0;
  return record.cpuMicros ?? record.cpuBudgetMicros;
}

/** True for a worker that is live and registered with admission: it can take work. */
export function servesWork(resident: Resident | undefined): boolean {
  return resident !== undefined && resident.state === 'live' && resident.registered;
}

export function limitOf(outcome: ResidentOutcome): Exclude<LimitEvent, 'pids'> {
  const attribution = outcome.record.attribution;
  if (attribution === 'memory-limit') return 'memory';
  if (attribution === 'cpu-budget') return 'cpu';
  if (attribution === 'elapsed-budget') return 'elapsed';
  return 'none';
}

export function declaredBytes(body: OutgoingBody | undefined): number | undefined {
  if (body === undefined) return undefined;
  if (body instanceof Uint8Array) return body.length;
  return typeof body === 'object' && body !== null ? body.maxBytes : undefined;
}
