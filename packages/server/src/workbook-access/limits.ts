/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Limits and work counters of the workbook read access boundary. The host sets the limits. The
 * facade owns the counters: integers only, no identity, no workbook data.
 */

import { ACCESS_FAILURES, type AccessFailure } from './types.ts';
import { REFUSAL_CODES } from '../authority/types.ts';

export interface WorkbookAccessLimits {
  /** Sessions that exist at the same time, in any phase before `closed`. */
  readonly maxSessions: number;
  /** Reads in flight for one session. */
  readonly maxReadsPerSession: number;
  /** Reads in flight for the facade. */
  readonly maxReadsTotal: number;
  /** A declared upload above this is refused before any pull. */
  readonly maxUploadBytes: number;
  readonly maxUploadChunkBytes: number;
  /**
   * Tenants with stable ordinals, with or without a session. An owner without a session stays
   * until the backend forgets it (`ownerForgotten`), so a reopen reaches the same budgets.
   */
  readonly maxOwnerTenants: number;
  /** Documents with stable ordinals, over all tenants, with or without a session. */
  readonly maxOwnerDocuments: number;
  /**
   * Documents with stable ordinals for one tenant, so one tenant cannot fill the table. The table
   * limit `maxOwnerDocuments` applies too.
   */
  readonly maxOwnerDocumentsPerTenant: number;
}

/** The design limits. They are also the ceilings: a host can lower a limit, never raise it. */
export const DEFAULT_WORKBOOK_ACCESS_LIMITS: WorkbookAccessLimits = Object.freeze({
  maxSessions: 64,
  maxReadsPerSession: 4,
  maxReadsTotal: 64,
  maxUploadBytes: 64 * 1024 * 1024,
  maxUploadChunkBytes: 1024 * 1024,
  maxOwnerTenants: 256,
  maxOwnerDocuments: 256,
  maxOwnerDocumentsPerTenant: 64,
});

export function resolveAccessLimits(
  overrides: Partial<WorkbookAccessLimits> | undefined
): WorkbookAccessLimits {
  return resolveLimits(DEFAULT_WORKBOOK_ACCESS_LIMITS, overrides);
}

/** Each limit is a positive safe integer at most its design value. */
function resolveLimits<T extends object>(defaults: T, overrides: Partial<T> | undefined): T {
  const merged: T = { ...defaults, ...overrides };
  for (const key of Object.keys(defaults) as (keyof T & string)[]) {
    const value: unknown = merged[key];
    if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 1) {
      throw new RangeError(`Workbook access limit ${key} must be a positive safe integer.`);
    }
    if (value > (defaults[key] as number)) {
      throw new RangeError(`Workbook access limit ${key} can be at most ${defaults[key]}.`);
    }
  }
  return Object.freeze(merged);
}

/**
 * Limits of the write queue of an editable facade. A write waits in its session's queue until the
 * writes before it and the reads in flight end. A queue that is full refuses with `busy` at
 * admission: a write is never dropped after the facade accepted it.
 */
export interface WorkbookEditLimits {
  /** The raw command bytes of one write. The design value is the command decoder's limit. */
  readonly maxWriteBytes: number;
  /** Writes queued or in flight for one session. */
  readonly maxWritesPerSession: number;
  /** Writes queued or in flight for the facade. Each holds at most `maxWriteBytes`. */
  readonly maxWritesTotal: number;
}

/** The design limits, also the ceilings. 16 writes hold at most 4 MiB of command bytes. */
export const DEFAULT_WORKBOOK_EDIT_LIMITS: WorkbookEditLimits = Object.freeze({
  maxWriteBytes: 256 * 1024,
  maxWritesPerSession: 4,
  maxWritesTotal: 16,
});

export function resolveEditLimits(
  overrides: Partial<WorkbookEditLimits> | undefined
): WorkbookEditLimits {
  return resolveLimits(DEFAULT_WORKBOOK_EDIT_LIMITS, overrides);
}

/** The write counters of an editable facade. A read-only facade has none. */
export interface WorkbookEditCounters {
  readonly writes: number;
  readonly writesRefused: number;
  /** Answers delivered to the host: committed, duplicate or refused commands. */
  readonly writesDelivered: number;
  /** Writes that ended `uncertain`. */
  readonly writesUncertain: number;
  /** Writes that a close or a dispose stopped while queued or in flight. */
  readonly writesAborted: number;
  readonly backendWrites: number;
  /** Commit checks that passed. Each is also a `publication` stage check. */
  readonly commitChecks: number;
  /** Writes queued or in flight now. */
  readonly writesPending: number;
}

export type MutableEditCounters = Mutable<Omit<WorkbookEditCounters, 'writesPending'>>;

export function emptyEditCounters(): MutableEditCounters {
  return {
    writes: 0,
    writesRefused: 0,
    writesDelivered: 0,
    writesUncertain: 0,
    writesAborted: 0,
    backendWrites: 0,
    commitChecks: 0,
  };
}

/** The most bytes of one saved file: one save slot (server design section 6, "Storage"). */
export const MAX_SAVE_OUTPUT_BYTES = 1024 * 1024 * 1024;

/**
 * Limits of the saves of a supervised editable facade. A save holds its grant and one copy until
 * its delivery ends: the host reads it to the end, releases it, or the deadline releases it.
 */
export interface WorkbookSaveLimits {
  /** Milliseconds from the result to the end of the delivery. The design job deadline is 60 s. */
  readonly maxDeliveryMs: number;
  /** Saves in flight or in delivery for the facade. One per session. */
  readonly maxSavesTotal: number;
}

/** The design limits, also the ceilings. */
export const DEFAULT_WORKBOOK_SAVE_LIMITS: WorkbookSaveLimits = Object.freeze({
  maxDeliveryMs: 60_000,
  maxSavesTotal: 4,
});

export function resolveSaveLimits(
  overrides: Partial<WorkbookSaveLimits> | undefined
): WorkbookSaveLimits {
  return resolveLimits(DEFAULT_WORKBOOK_SAVE_LIMITS, overrides);
}

/** The save counters of a supervised editable facade. Other facades have none. */
export interface WorkbookSaveCounters {
  readonly saves: number;
  readonly savesRefused: number;
  readonly backendSaves: number;
  /** Copies that reached the host. */
  readonly copiesDelivered: number;
  /** Deliveries that the host read to the end, with the bytes of the header. */
  readonly copiesCompleted: number;
  /** Deliveries that ended without a complete read: refused, expired, failed or released. */
  readonly copiesStopped: number;
  /** Copies released to the backend, delivered or not. Each copy once. */
  readonly copiesReleased: number;
  /** Chunks and bytes that reached the host. */
  readonly chunksDelivered: number;
  readonly bytesDelivered: number;
  /** Saves in flight or in delivery now. */
  readonly savesActive: number;
}

export type MutableSaveCounters = Mutable<Omit<WorkbookSaveCounters, 'savesActive'>>;

export function emptySaveCounters(): MutableSaveCounters {
  return {
    saves: 0,
    savesRefused: 0,
    backendSaves: 0,
    copiesDelivered: 0,
    copiesCompleted: 0,
    copiesStopped: 0,
    copiesReleased: 0,
    chunksDelivered: 0,
    bytesDelivered: 0,
  };
}

/** The work counters of the facade. */
export interface WorkbookAccessCounters {
  readonly opens: number;
  readonly opensRefused: number;
  readonly reads: number;
  readonly readsRefused: number;
  readonly closes: number;
  readonly pagesDelivered: number;
  /** Pages that arrived but were refused after the await, and given to `backend.discard`. */
  readonly pagesDiscarded: number;
  readonly backendOpens: number;
  readonly backendReads: number;
  readonly backendCloses: number;
  /** Backend closes that threw: refused handoffs. The session keeps its lock until a retry. */
  readonly backendCloseFailures: number;
  /**
   * Close attempts after a refused handoff: from a close, a dispose, or the cleanup retry that an
   * admitted open makes for a failed open whose handle the host never got.
   */
  readonly closeRetries: number;
  /** Sessions freed because the backend confirmed their release (`isReleased`). */
  readonly releasesConfirmed: number;
  readonly uploadChunks: number;
  readonly uploadBytes: number;
  /** Grant checks that the facade asked for, by stage. The authority counts them too. */
  readonly stageChecks: Readonly<
    Record<'admission' | 'staging' | 'execution' | 'publication' | 'delivery', number>
  >;
  /** Reads aborted by a close. */
  readonly readsAborted: number;
  /** Sessions that hold a slot and a document lock, in any phase before `closed`. */
  readonly sessionsOpen: number;
  /** Of those, the sessions whose close handoff the backend refused. */
  readonly sessionsRetained: number;
  /** Tenants with stable ordinals, with or without a session. */
  readonly ownerTenants: number;
  /** Documents with stable ordinals, with or without a session. */
  readonly ownerDocuments: number;
  /** Owners dropped after the backend confirmed that it forgot them. */
  readonly ownersForgotten: number;
  /** Calls of `ownerForgotten`, at most `RECLAIM_CHECKS` for one open. */
  readonly ownerChecks: number;
  /** Of `ownerDocuments`, the documents without a session. */
  readonly ownerDocumentsIdle: number;
  /** Opens refused because the owner tables were full and no owner could go. */
  readonly ownerRefusals: number;
  readonly readsInFlight: number;
  /** Refusals by code. Every code is present, so a missing key is a fault, not a zero. */
  readonly refusals: Readonly<Record<AccessFailure, number>>;
  /** Present only in an editable facade. */
  readonly edits?: WorkbookEditCounters;
  /** Present only in a supervised editable facade. */
  readonly saves?: WorkbookSaveCounters;
}

type Mutable<T> = { -readonly [K in keyof T]: T[K] };

export type MutableAccessCounters = Mutable<
  Omit<
    WorkbookAccessCounters,
    | 'stageChecks'
    | 'refusals'
    | 'sessionsOpen'
    | 'sessionsRetained'
    | 'readsInFlight'
    | 'ownerTenants'
    | 'ownerDocuments'
    | 'ownersForgotten'
    | 'ownerChecks'
    | 'ownerDocumentsIdle'
    | 'edits'
    | 'saves'
  >
> & {
  stageChecks: Mutable<WorkbookAccessCounters['stageChecks']>;
  refusals: Record<AccessFailure, number>;
};

export function emptyAccessCounters(): MutableAccessCounters {
  const refusals = Object.create(null) as Record<AccessFailure, number>;
  for (const code of [...ACCESS_FAILURES, ...REFUSAL_CODES]) refusals[code] = 0;
  return {
    opens: 0,
    opensRefused: 0,
    reads: 0,
    readsRefused: 0,
    closes: 0,
    pagesDelivered: 0,
    pagesDiscarded: 0,
    backendOpens: 0,
    backendReads: 0,
    backendCloses: 0,
    backendCloseFailures: 0,
    closeRetries: 0,
    releasesConfirmed: 0,
    ownerRefusals: 0,
    uploadChunks: 0,
    uploadBytes: 0,
    stageChecks: { admission: 0, staging: 0, execution: 0, publication: 0, delivery: 0 },
    readsAborted: 0,
    refusals,
  };
}
