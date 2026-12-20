/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The integration surface of admission. The supervisor passes request metadata in and executes the
 * returned effects. Admission runs no handler, touches no storage, launches nothing and calls no
 * transport. Effects carry identifiers, because the trusted supervisor routes them. Records carry
 * run-local job ordinals and fixed codes only, so a diagnostic sink can keep them.
 */
import type {
  CancelReason,
  EndCause,
  JobPhase,
  QueueKind,
  RefusalReason,
  WorkTrust,
} from './codes';
import type { AdmissionLimits } from './limits';

/** A monotonic clock in milliseconds. Tests supply a manual clock. */
export interface MonotonicClock {
  nowMs(): number;
}

/**
 * Request metadata, read before any body byte. Identifiers are positive safe integers. The
 * supervisor fills `trust` and `worker` from its own state, never from a client field.
 */
export interface AdmissionRequest {
  readonly queue: QueueKind;
  readonly trust: WorkTrust;
  readonly tenant: number;
  readonly workbook: number;
  readonly session: number;
  /** A calculation: the edit revision to calculate. An edit: its base revision. */
  readonly revision: number;
  readonly request: number;
  /** The run-local ordinal of the worker that holds the session (from residency). */
  readonly worker: number;
  readonly metadataBytes: number;
  /** Declared body bytes. Zero for a calculation. At least one for an edit. */
  readonly bodyBytes: number;
  /** Conservative memory estimate for staging, work and serialization. An edit covers its body. */
  readonly memoryBytes: number;
  /**
   * The workload class, a positive identifier that the supervisor assigns from a fixed catalog
   * (for example dirty calculation, full calculation or rebuild). Only requests with the same
   * scope join one run. Edits use one scope for every batch.
   */
  readonly scope: number;
  /**
   * The canonical request content, when the fixed body size and scope do not show it (for example
   * a read query). A request identity names one content: a duplicate, a live one or a retry after
   * a failure, with another content is `request-reused`. At most `MAX_CONTENT_CHARS` characters.
   */
  readonly content?: string | undefined;
  /**
   * The request changes nothing durable (a read). Its queue and priority stay the same. A success
   * that ends after a stop request (a client cancel, a budget or a deadline) is `cancelled`, as a
   * calculation, so its result is never delivered and an exact retry may run again.
   */
  readonly readOnly?: boolean | undefined;
  /**
   * The identity of the verified stored bytes that the session opened its revision from: the
   * lowercase hexadecimal SHA-256 of the checkpoint that residency verified, never a caller value.
   * Absent: no stored bytes (the empty tag). Revisions restart for each stored input, so the same
   * revision of other bytes is another input with its own budget, attempts and failures, while the
   * same bytes find their input again. Kept only inside the workbook ledger: never in a record.
   */
  readonly inputTag?: string | undefined;
}

/** The longest `AdmissionRequest.content`: the ledger keeps it for each request identity. */
export const MAX_CONTENT_CHARS = 256;

export type Intake = 'open' | 'paused';

export type SubmitResult =
  | {
      readonly ok: true;
      /**
       * `duplicate`: the same request with the same content is already queued or running, so no
       * work is added. `attempt` is provisional: the start effect gives the final attempt number,
       * because a run that ends first can change the count.
       */
      readonly outcome: 'queued' | 'coalesced' | 'duplicate';
      readonly job: number;
      readonly attempt: number;
      /** Edits only: `paused` asks the transport to stop reading more edits for this session. */
      readonly intake: Intake;
      readonly effects: readonly AdmissionEffect[];
    }
  | { readonly ok: false; readonly reason: RefusalReason };

/**
 * Effects to execute. `submit` returns only the cancel of a run that it supersedes. A queued job
 * that expired during a submit reports its `ended` effect from the next `dispatch` or `tick`.
 */
export type AdmissionEffect =
  | {
      readonly kind: 'start';
      readonly job: number;
      readonly queue: QueueKind;
      readonly attempt: number;
      readonly tenant: number;
      readonly workbook: number;
      readonly session: number;
      readonly revision: number;
      /** Every request that this run serves, the first one first. */
      readonly requests: readonly number[];
      readonly worker: number;
      /** The earlier attempt that this attempt retries, if any. */
      readonly retryOf: number | undefined;
      /**
       * The elapsed deadline of this attempt on the supplied clock. The elapsed budget includes the
       * queue wait of this attempt and the time charged to earlier attempts at the same input.
       */
      readonly deadlineMs: number;
      /** CPU left in the input budget after earlier attempts. */
      readonly cpuRemainingMicros: number;
    }
  | {
      readonly kind: 'cancel';
      readonly job: number;
      readonly worker: number;
      readonly reason: CancelReason;
      /** Admission asks to terminate the worker if no acknowledgement arrives by this time. */
      readonly ackDeadlineMs: number;
    }
  | { readonly kind: 'terminate'; readonly worker: number; readonly reason: 'cancel-timeout' }
  | {
      readonly kind: 'ended';
      readonly job: number;
      readonly queue: QueueKind;
      readonly session: number;
      /** Every request that this job served. Each one ends with this cause. */
      readonly requests: readonly number[];
      readonly cause: EndCause;
      /** Why admission stopped the job, when it asked (`JobRecord.cancelReason`). */
      readonly cancelReason?: CancelReason;
      /** A calculation that did not run keeps its invalidations for the next run. */
      readonly invalidationsRetained: boolean;
    }
  | { readonly kind: 'resume-intake'; readonly session: number };

export interface ProgressReport {
  readonly phase: JobPhase;
  /** CPU of this attempt so far, from the process-group reading. It never decreases. */
  readonly cpuMicros: number;
}

export type ProgressResult =
  | {
      readonly known: true;
      readonly forward: boolean;
      readonly effects: readonly AdmissionEffect[];
    }
  | { readonly known: false };

/**
 * How the worker ended an attempt. `refused` is a typed refusal of valid input, for example an
 * invalid user edit. It is the final answer for that request: the same request is then a duplicate.
 * It never counts as a worker fault, and its CPU stays charged to the input. `failed` is a fault in
 * the worker.
 */
export type FinishOutcome = 'completed' | 'refused' | 'failed' | 'cancelled';

export interface FinishReport {
  readonly outcome: FinishOutcome;
  /** The executor measured the full elapsed allowance before the host's next clock tick. */
  readonly elapsedExhausted?: true;
  /** Final CPU of this attempt, from the process-group reading. */
  readonly cpuMicros: number;
  /**
   * The operation never began: a host gate denied it, or it stopped before its begin. Without an
   * earlier stop reason (a budget or a cancel), the job ends as a client cancellation: its attempt
   * is withdrawn, so later requests of the same input are not refused for attempts.
   */
  readonly notStarted?: boolean | undefined;
}

/** One ended job, without identifiers or request values. */
export interface JobRecord {
  /** The run-local ordinal of this attempt. */
  readonly job: number;
  /** The run-local ordinal of the attempt that this one retried. */
  readonly retryOf: number | undefined;
  readonly queue: QueueKind;
  readonly trust: WorkTrust;
  readonly attempt: number;
  /** The last phase that the worker confirmed. It survives worker loss. */
  readonly phase: JobPhase;
  readonly cause: EndCause;
  readonly cancelReason: CancelReason | undefined;
  readonly enqueuedAtMs: number;
  readonly startedAtMs: number | undefined;
  readonly endedAtMs: number;
  readonly queueWaitMs: number;
  readonly runMs: number;
  readonly cpuAttemptMicros: number;
  readonly cpuJobMicros: number;
  /** Elapsed time charged to the input so far, queue waits included, before a completion clears it. */
  readonly elapsedJobMs: number;
  /** Requests served by this job, the first included. The effects carry the exact set. */
  readonly contributors: number;
}

/** Sizes of the bounded tables, for tests and operational checks. */
export interface AdmissionSizes {
  readonly ledgers: number;
  readonly sessions: number;
  readonly links: number;
  readonly inputs: number;
  readonly owners: number;
  readonly lanes: number;
  readonly jobs: number;
  readonly retryBuckets: number;
}

export interface ControllerOptions {
  readonly clock: MonotonicClock;
  /** Resolved limits. Use `resolveAdmissionLimits`. Defaults to the design profile. */
  readonly limits?: AdmissionLimits;
  /** Trusted tenant weight, from 1 to `tenantWeightMax`. Defaults to 1 for every tenant. */
  readonly weightOf?: (tenant: number) => number;
  /**
   * One running job per worker, for a supervisor with one operation slot per worker. A queued job
   * stays queued until the slot is free, so its memory check, expiry and deadlines apply at its real
   * start, and a loss charges only the job that ran. A ready edit preempts a running calculation on
   * its worker once and starts when the calculation ends. Defaults to false: one edit and one
   * calculation can run together on a worker.
   */
  readonly exclusiveWorker?: boolean;
}
