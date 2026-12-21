/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The public records that the authority gives out, and the counters of the `access.revoke` work
 * check. Every record is frozen. The authority never reads a record back from a caller: it reads
 * its own private state, keyed by the identity of the record object or by the minted identity.
 */

import type {
  DocumentId,
  GrantToken,
  JobId,
  PrincipalId,
  SnapshotId,
  SourceId,
  TenantId,
} from './identity.ts';
import type { GrantScopeInput } from './scope.ts';
import type { AuthorityStage, DocumentOperation } from './types.ts';

/** What the host grants: one principal of one tenant, an exact scope and an expiry. */
export interface GrantInput {
  readonly tenant: string;
  readonly principal: string;
  readonly scope: GrantScopeInput;
  /** Absolute expiry in the injected clock's milliseconds. */
  readonly expiresAt: number;
}

export interface GrantInfo {
  readonly token: GrantToken;
  readonly tenant: TenantId;
  readonly principal: PrincipalId;
  readonly issuedAt: number;
  readonly expiresAt: number;
  /** Increases by one for each scope change. */
  readonly revision: number;
}

/** One snapshot version that a decision pins until it is released. */
export interface PinnedSnapshot {
  readonly source: SourceId;
  readonly snapshot: SnapshotId;
  readonly version: number;
  readonly digest: string;
}

/**
 * An admitted request. The object is a handle: the authority keeps the state behind it. A copy
 * with the same fields is not a decision, and changing the fields changes nothing.
 */
export interface AccessDecision {
  readonly id: string;
  /** The tenant of the grant that admitted the decision. */
  readonly tenant: TenantId;
  /** The principal of the grant that admitted the decision. */
  readonly principal: PrincipalId;
  readonly document: DocumentId;
  readonly operation: DocumentOperation;
  readonly snapshots: readonly PinnedSnapshot[];
  /** The job whose output a delivery decision covers, or `null`. */
  readonly job: JobId | null;
}

/** The result of a check of a decision at one stage. */
export interface ConfirmedAccess {
  readonly stage: AuthorityStage;
  readonly decision: string;
  readonly grantRevision: number;
  /** False if a pinned input or the source of a completed output has changed. */
  readonly snapshotsCurrent: boolean;
}

/** The `access.revoke` work check counters. */
export interface AuthorityCounters {
  /** Checks of a grant against the live record, at any stage. */
  readonly grantChecks: number;
  readonly grantDenials: number;
  readonly activeDecisions: number;
  /** Snapshot references that live decisions hold. */
  readonly activeReferences: number;
  readonly referencesReleased: number;
  readonly revocations: number;
  readonly scopeChanges: number;
  readonly jobAdmissions: number;
  readonly jobReplays: number;
  readonly jobRefusals: number;
  readonly deliveryChecks: number;
  readonly deliveryDenials: number;
  /** Refusals that require a resynchronization (`RESYNC_REQUIRED`). */
  readonly resyncRefusals: number;
  readonly disposals: number;
}

export interface SweepReport {
  readonly expiredGrants: number;
  readonly forgottenGrants: number;
  readonly retiredSnapshots: number;
  /** Finished jobs past `jobRetentionMs`, now known only by key tombstone and watermark. */
  readonly expiredJobs: number;
  /** Key tombstones past `jobKeyRetentionMs`. */
  readonly forgottenJobKeys: number;
}

export type MutableCounters = { -readonly [K in keyof AuthorityCounters]: AuthorityCounters[K] };

export function emptyCounters(): MutableCounters {
  return {
    grantChecks: 0,
    grantDenials: 0,
    activeDecisions: 0,
    activeReferences: 0,
    referencesReleased: 0,
    revocations: 0,
    scopeChanges: 0,
    jobAdmissions: 0,
    jobReplays: 0,
    jobRefusals: 0,
    deliveryChecks: 0,
    deliveryDenials: 0,
    resyncRefusals: 0,
    disposals: 0,
  };
}
