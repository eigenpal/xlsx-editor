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
  const merged: WorkbookAccessLimits = { ...DEFAULT_WORKBOOK_ACCESS_LIMITS, ...overrides };
  for (const key of Object.keys(DEFAULT_WORKBOOK_ACCESS_LIMITS) as (keyof WorkbookAccessLimits)[]) {
    const value: unknown = merged[key];
    if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 1) {
      throw new RangeError(`Workbook access limit ${key} must be a positive safe integer.`);
    }
    if (value > DEFAULT_WORKBOOK_ACCESS_LIMITS[key]) {
      throw new RangeError(
        `Workbook access limit ${key} can be at most ${DEFAULT_WORKBOOK_ACCESS_LIMITS[key]}.`
      );
    }
  }
  return Object.freeze(merged);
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
