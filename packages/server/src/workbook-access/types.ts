/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Types of the workbook read access boundary (server-workbook-calculation task 2.2).
 *
 * The facade sits between a trusted host and one injected backend (the supervisor adapter). It
 * holds no workbook data: it never parses, decodes or inspects an upload, a summary or a page.
 * It checks the host grant with the real authority gate at every stage, bounds the work it
 * admits, and releases every resource on every exit. Scheduling, sessions and budgets are
 * project decisions: ECMA-376 does not cover them.
 */

import type { DocumentId } from '../authority/identity.ts';
import type { AuthorityStage, RefusalCode } from '../authority/types.ts';
import type { CalculationRequest } from '../workbook-calculation/request/types.ts';
import type {
  CalculationCounts,
  CalculationDiagnostic,
  CalculationFailureCode,
  CalculationReplySuccess,
  CalculationRunKind,
} from '../workbook-wire/calculation-reply.ts';
import type { OwnerKey } from './ordinals.ts';

export type { OwnerKey } from './ordinals.ts';

/** Run-local numeric keys that the facade mints. Never reused, never derived from file data. */
export interface BackendKey {
  /**
   * One stable ordinal per tenant. It stays the same across sessions until the backend confirms
   * with `ownerForgotten` that it holds no memory of the tenant.
   */
  readonly tenant: number;
  /**
   * One stable ordinal per document of a tenant, never shared with another tenant. It stays the
   * same across reopens until the backend confirms with `ownerForgotten` that it forgot it.
   */
  readonly workbook: number;
  /** A fresh ordinal for each open. Never reused, so a late reply cannot reach a new session. */
  readonly session: number;
}

/**
 * The explicit upload that the host chose, as the backend sees it. The facade owns the source
 * iterator: it checks the grant before and after each pull, bounds each chunk and the total, and
 * gives the backend a copy of each chunk, so a later change by the host cannot reach it.
 */
export interface BackendUpload {
  readonly declaredBytes: number;
  readonly chunks: AsyncIterable<Uint8Array>;
}

/** A measured resource limit or admission decision. No worker or host text can pass through. */
export const RESOURCE_FAILURES = [
  'cpu-limit',
  'memory-limit',
  'pids-limit',
  'cpu-budget',
  'elapsed-budget',
  'budget-exhausted',
  'maintenance-budget',
  'memory-soft-limit',
  'memory-unmeasured',
  'quarantined',
  'attempts',
  'retry-rate',
  'ledger-full',
] as const;
export type ResourceFailure = (typeof RESOURCE_FAILURES)[number];
export function isResourceFailure(reason: unknown): reason is ResourceFailure {
  return typeof reason === 'string' && RESOURCE_FAILURES.some((code) => code === reason);
}

/** Resource and capacity failures reach the host. Unknown backend failures stay private. */
export const BACKEND_FAILURES = [
  ...RESOURCE_FAILURES,
  'refused',
  'busy',
  'package',
  'limits',
  'capacity',
  'storage',
  'worker',
  'cancelled',
] as const;
export type BackendFailure = (typeof BACKEND_FAILURES)[number];

export type BackendOpenResult<Summary> =
  | {
      readonly ok: true;
      /** The backend's load identity, such as the worker launch number. */
      readonly epoch: number;
      /** The edit revision that the backend loaded. */
      readonly revision: number;
      readonly summary: Summary;
      /**
       * Editable sessions only: the writer generation, exactly 32 lowercase hexadecimal
       * characters. It becomes the handle generation. A read-only facade ignores it.
       */
      readonly generation?: string;
    }
  | { readonly ok: false; readonly failure: BackendFailure };

export type BackendReadResult<Page> =
  | {
      readonly ok: true;
      readonly epoch: number;
      readonly revision: number;
      readonly page: Page;
    }
  | { readonly ok: false; readonly failure: BackendFailure };

/**
 * The narrow port of one backend. The facade calls `open` at most once per session, and `read`
 * only for an open session. After `open` started, it calls `close` on every exit until one call
 * succeeds: again after a refused handoff, and not at all when `isReleased` confirms a release.
 */
export interface WorkbookReadBackend<Summary, Request, Page> {
  /**
   * Copies and bounds an untrusted read request for the session `key`. Gives `null` to refuse it.
   * Synchronous, so the copy exists before the first await of the read. `revision` is the
   * session revision that the facade delivered last: the open revision, or the revision after
   * the last delivered write.
   */
  parseRead(input: unknown, key: BackendKey, revision: number): Request | null;
  /**
   * Opens the session from the upload. `checkExecution` checks the grant at `execution` and the
   * session again. Call it right before each step of execution work, such as a launch or a retry
   * after a recovery. When it returns `false`, stop and return any failure: the facade gives the
   * host the exact refusal that the check found, and closes the backend session. It returns
   * `false` after the open ends, and after the upload stopped.
   */
  open(
    key: BackendKey,
    upload: BackendUpload,
    signal: AbortSignal,
    checkExecution?: () => boolean
  ): Promise<BackendOpenResult<Summary>>;
  /**
   * Reads one page. `checkExecution` checks the grant at `execution` and the session again. Call
   * it right before each retry after a recovery. When it returns `false`, stop and return any
   * failure: the facade gives the host the exact refusal that the check found. It returns `false`
   * after the read ends.
   */
  read(
    key: BackendKey,
    request: Request,
    signal: AbortSignal,
    checkExecution?: () => boolean
  ): Promise<BackendReadResult<Page>>;
  /** Final synchronous publication check for backends that can replace the result of a revision. */
  pageCurrent?(key: BackendKey, page: Page): boolean;
  /** Releases a page that the facade did not deliver. */
  discard?(page: Page): void;
  /**
   * Releases the backend session. Idempotent on the backend side. A throw or a rejection means
   * the backend refused the handoff and still holds the session: the facade keeps its document
   * lock and retries on a later close or dispose.
   */
  close(key: BackendKey): Promise<void>;
  /**
   * Optional, trusted and synchronous: `true` only when the backend definitively released the
   * session of `key` on its own (expiry or loss) or after a refused handoff. The facade then frees
   * the document lock and the slot without a close. It must not throw, and any answer other than
   * `true` means "not released". Called for at most `maxSessions` keys per sweep.
   */
  isReleased?(key: BackendKey): boolean;
  /**
   * Optional, trusted and synchronous: `true` only when the backend holds no memory of the owner
   * (`workbook` absent: the tenant itself): no budget, charge, failure, quota, request identity or
   * floor under these ordinals, and no work that can add one. The facade then may drop the owner,
   * and a later open of it gets new ordinals. Without this method, or on any other answer or a
   * throw, the owner keeps its ordinals: the facade refuses new owners when its tables are full,
   * rather than forget a budget. Called only for owners without a session, at most
   * `RECLAIM_CHECKS` times for one open.
   */
  ownerForgotten?(owner: OwnerKey): boolean;
}

/** What the host chooses for one open. Never taken from workbook data. */
export interface OpenReadInput {
  /** The grant token of the session owner. */
  readonly token: string;
  /** Must equal the tenant of the grant. */
  readonly tenant: string;
  /** Must equal the principal of the grant: the one owner of the session. */
  readonly principal: string;
  /** Must equal the document of the grant. */
  readonly document: DocumentId;
  readonly upload: {
    readonly declaredBytes: number;
    readonly chunks: AsyncIterable<Uint8Array>;
  };
}

/**
 * A read session. A handle is the identity: a copy with the same fields is refused, and a
 * handle of a closed session never names a later session.
 */
export interface ReadSessionHandle {
  readonly session: string;
  /** New for each open. */
  readonly generation: string;
}

/** Why the facade refused. Authority codes pass through unchanged. */
export const ACCESS_FAILURES = [
  ...RESOURCE_FAILURES,
  'invalid-request',
  'limit-exceeded',
  'document-busy',
  'busy',
  'upload-too-large',
  'upload-incomplete',
  'upload-chunk-too-large',
  /** A chunk of zero bytes. Each pull must make progress, so pulls are bounded by the size. */
  'upload-chunk-empty',
  /** The host upload stream failed. */
  'upload-failed',
  /** A host callback of the facade, such as the generation source, failed. */
  'host-failed',
  'wrong-principal',
  'tenant-mismatch',
  'document-mismatch',
  'unknown-session',
  'session-closed',
  'session-reloaded',
  'backend-failed',
  /** The backend has no safe worker or storage slot for the session. */
  'capacity',
  /** The backend cancelled the work. */
  'cancelled',
  /** The backend released the session on its own, such as after an idle expiry or a loss. */
  'session-released',
  /** The backend refused the close handoff. The session keeps its lock until a retry. */
  'close-failed',
  /**
   * Editable sessions only. A write can have been committed, but the facade cannot tell. Retry
   * the same command bytes: the receipt window answers a committed one as a duplicate. Reads of
   * the session are refused with this code until a later write gives a delivered answer.
   */
  'uncertain',
  /** Editable sessions only. The backend has no room to record the edit. */
  'write-capacity',
  // Saves (`saves.ts`). The save policy and the supervisor give the first ten.
  /** The edits are not calculated and the file asks for calculation on save. See `offers`. */
  'calculation-required',
  /** An unattended caller asked for a stale save. */
  'unattended-stale',
  'calculation-failed',
  'calculation-unavailable',
  /** The request names another revision than the one that the session delivered last. */
  'stale-revision',
  /** The writer stopped or no longer holds the session lease. */
  'lease-lost',
  /** The file is larger than the caller's `maxOutputBytes`. */
  'too-large',
  /** The workbook holds content that a save cannot keep safely. */
  'unsupported',
  'save-failed',
  /** No save slot is free or the journal only supports replay. */
  'save-capacity',
  /** The delivery stayed open past its deadline, and it was released. */
  'delivery-expired',
  /** The delivered bytes do not match the saved header, or the copy failed during delivery. */
  'delivery-failed',
  // Calculations (`calculations.ts`).
  /** The worker refused the calculation request: the refusal names the exact `calculation`. */
  'calculation-refused',
  /** A write of the session stopped the calculation. Nothing was published for it. */
  'preempted',
] as const;
export type AccessFailure = (typeof ACCESS_FAILURES)[number] | RefusalCode;

export type AccessResult<T> =
  | { readonly ok: true; readonly value: T }
  | { readonly ok: false; readonly failure: AccessFailure; readonly stage: AuthorityStage };

export interface OpenedSession<Summary> {
  readonly handle: ReadSessionHandle;
  readonly revision: number;
  readonly summary: Summary;
}

export interface DeliveredPage<Page> {
  readonly revision: number;
  readonly page: Page;
}

/** The kinds of save that a host asks for. `after-calculation` is internal to the supervisor. */
export const SAVE_KINDS = ['plain', 'stale-save', 'calculate-and-save'] as const;
export type SaveKind = (typeof SAVE_KINDS)[number];

/** The actions that a refused save can offer. */
export const SAVE_OFFERS = ['calculate-and-save', 'stale-save'] as const;
export type SaveOffer = (typeof SAVE_OFFERS)[number];

/** The save failures that a backend can give in addition to `BackendFailure`. */
export const SAVE_FAILURES = [
  'calculation-required',
  'unattended-stale',
  'calculation-failed',
  'calculation-unavailable',
  'stale-revision',
  'lease-lost',
  'too-large',
  'unsupported',
  'save-failed',
  'save-capacity',
] as const;
export type SaveBackendFailure = BackendFailure | (typeof SAVE_FAILURES)[number];

/** One save as the backend receives it. The facade copied every field. */
export interface BackendSaveRequest {
  /** The handle generation: the writer generation of the open. */
  readonly generation: string;
  /** The session revision that the facade delivered last, which the host named. */
  readonly revision: number;
  readonly kind: SaveKind;
  readonly unattended: boolean;
  /** A positive count of bytes, at most `MAX_SAVE_OUTPUT_BYTES`. */
  readonly maxOutputBytes: number;
}

/**
 * The checks of one save, each valid only while its stage can run. Each confirms every grant
 * decision of the save and the session. Call `execution` right before each step of execution
 * work, `publication` right before the copy is published (after it is complete and fenced), and
 * `delivery` before each read of a chunk. When one returns `false`, stop: the facade gives the
 * host the refusal that the check found.
 */
export interface SaveChecks {
  /** Restoring an existing session belongs to its holder, independently of any one save. */
  readonly session: AbortSignal;
  readonly execution: () => boolean;
  readonly publication: () => boolean;
  readonly delivery: () => boolean;
}

/** The copy of a saved file, as the backend lends it. The facade reads each field once. */
export interface BackendCopy {
  readonly chunks: AsyncIterable<Uint8Array>;
  /** Releases the copy. Idempotent. The facade calls it on every exit of the delivery. */
  release(): Promise<void>;
}

export type BackendSaveResult =
  | {
      readonly ok: true;
      readonly epoch: number;
      /** The header of the saved file. The facade checks each field once. */
      readonly header: unknown;
      readonly delivery: BackendCopy;
    }
  | {
      readonly ok: false;
      readonly failure: SaveBackendFailure;
      readonly offers?: readonly SaveOffer[];
    };

/**
 * A backend for editable sessions that also saves. The facade calls `save` for one save at a
 * time per session, never while a read or a write of that session is in flight.
 */
export interface WorkbookSaveBackend<Summary, Request, Page, Answer> extends WorkbookEditBackend<
  Summary,
  Request,
  Page,
  Answer
> {
  /**
   * Optional: runs one calculation (`calculations.ts`). Without it the facade refuses each
   * calculation with `calculation-unavailable`. Call `checkExecution` right before each step of
   * execution work. A write of the session can arrive while it runs: the backend then stops the
   * calculation and gives `preempted`. `signal` stops this calculation; `session` aborts only when
   * the session closes, so a restore of the session uses it, as a save does (`SaveChecks`).
   */
  calculate?(
    key: BackendKey,
    request: BackendCalculateRequest,
    signal: AbortSignal,
    checkExecution: () => boolean,
    session: AbortSignal
  ): Promise<BackendCalculateResult>;
  /** Verify the current writer and sequence at delivery, after the last authority check. */
  calculationCurrent?(key: BackendKey, answer: CalculationReplySuccess): boolean;
  save(
    key: BackendKey,
    request: BackendSaveRequest,
    signal: AbortSignal,
    checks: SaveChecks
  ): Promise<BackendSaveResult>;
}

/** The edit failures that a backend can give in addition to `BackendFailure`. */
export type EditBackendFailure = BackendFailure | 'uncertain' | 'write-capacity';

/** One write as the backend receives it. The facade made `bytes`: an owned copy. */
export interface BackendWriteRequest {
  /** The handle generation: the writer generation of the open. */
  readonly generation: string;
  /** The session revision that the facade delivered last. The durable one can be later. */
  readonly revision: number;
  readonly bytes: Uint8Array;
}

export type BackendWriteResult<Answer, Summary> =
  | {
      readonly ok: true;
      readonly epoch: number;
      /**
       * The committed revision after the write, from the worker. `null` when the answer carries
       * no revision that the worker vouches for: the facade then keeps its own revision.
       */
      readonly revision: number | null;
      readonly answer: Answer;
      readonly summary: Summary;
    }
  | {
      readonly ok: false;
      readonly failure: EditBackendFailure;
      /**
       * With `write-capacity` only: the durable revision at which the worker found no receipt of
       * the command. It settles an earlier `uncertain` write of the session at that revision.
       */
      readonly revision?: number;
    };

/**
 * A backend for editable sessions. The facade calls `write` for one write at a time per session,
 * never while a read of that session is in flight.
 */
export interface WorkbookEditBackend<Summary, Request, Page, Answer> extends WorkbookReadBackend<
  Summary,
  Request,
  Page
> {
  /**
   * Runs one write. Call `checkExecution` right before each step of execution work, as for a
   * read. Call `checkCommit` right before the durable commit, and commit only when it returns
   * `true`. Each is valid only while this write is in flight. After a `true` from `checkCommit`,
   * a failure or an undelivered answer is `uncertain` for the host.
   */
  write(
    key: BackendKey,
    request: BackendWriteRequest,
    signal: AbortSignal,
    checkExecution: () => boolean,
    checkCommit: () => boolean
  ): Promise<BackendWriteResult<Answer, Summary>>;
}

/** A delivered write: the answer, the current summary and the session revision after it. */
export interface DeliveredWrite<Answer, Summary> {
  readonly revision: number;
  readonly answer: Answer;
  readonly summary: Summary;
}

/** One calculation as the backend receives it (server task 3.7). The facade validated a copy. */
export interface BackendCalculateRequest {
  /** The handle generation: the writer generation of the open. */
  readonly generation: string;
  /** The session revision that the facade delivered last. The request pins it. */
  readonly revision: number;
  readonly calculation: CalculationRequest;
}

/** The calculation failures that a backend can give in addition to `BackendFailure`. */
export const CALCULATE_BACKEND_FAILURES = [
  'stale-revision',
  'lease-lost',
  'preempted',
  'calculation-refused',
  'calculation-failed',
  'calculation-unavailable',
] as const;
export type CalculateBackendFailure = BackendFailure | (typeof CALCULATE_BACKEND_FAILURES)[number];

export type BackendCalculateResult =
  | {
      readonly ok: true;
      readonly epoch: number;
      /**
       * The fixed reply of the worker. The supervisor and facade both check it.
       * The host binds the next read to the launch. The client never receives a lease.
       */
      readonly reply: CalculationReplySuccess;
      /** The caller joined a run of the same request in flight: no extra evaluation. */
      readonly joined: boolean;
    }
  | {
      readonly ok: false;
      readonly failure: CalculateBackendFailure;
      /** The exact code of the worker reply, when there is one. */
      readonly calculation?: CalculationFailureCode;
    };

/**
 * A delivered calculation: revisions, codes and aggregate counts only, never a value, a formula
 * or an address. The result is current for `revision` and the writer `generation` of the handle.
 */
export interface DeliveredCalculation {
  /** The private host must bind each calculated page to this worker launch. */
  readonly writerToken: number;
  readonly revision: number;
  /** The sequence of the published result of the writer. */
  readonly resultSequence: number;
  readonly generation: string;
  readonly run: CalculationRunKind;
  readonly counts: CalculationCounts;
  readonly diagnostic: CalculationDiagnostic | null;
  readonly joined: boolean;
}

export type CalculationAccessResult =
  | { readonly ok: true; readonly value: DeliveredCalculation }
  | {
      readonly ok: false;
      readonly failure: AccessFailure;
      readonly stage: AuthorityStage;
      readonly calculation?: CalculationFailureCode;
    };
