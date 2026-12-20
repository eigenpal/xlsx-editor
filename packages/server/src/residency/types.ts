/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Identities, refusal reasons, steps and results of the residency owner (server-workbook-calculation
// task 1.3, design section 6 "Resource limits and failure containment"). Scheduling, storage
// reservations and eviction are project decisions: ECMA-376 does not cover them. The evidence is the
// synthetic cases in `__tests__`.
//
// Every identity is a positive safe integer with its own brand, so a session cannot stand in for a
// workbook or a revision. Reasons and steps are fixed unions. Diagnostics carry only these codes,
// counts and run-local action ordinals, never an identity or a byte of workbook data.

declare const brand: unique symbol;
type Branded<T, B extends string> = T & { readonly [brand]: B };

export type TenantId = Branded<number, 'TenantId'>;
export type WorkbookId = Branded<number, 'WorkbookId'>;
export type SessionId = Branded<number, 'SessionId'>;
export type RevisionId = Branded<number, 'RevisionId'>;

function positive(value: unknown): value is number {
  return typeof value === 'number' && Number.isSafeInteger(value) && value > 0;
}

/** Returns the identity, or `null` when the value is not a positive safe integer. */
export function tenantId(value: unknown): TenantId | null {
  return positive(value) ? (value as TenantId) : null;
}
export function workbookId(value: unknown): WorkbookId | null {
  return positive(value) ? (value as WorkbookId) : null;
}
export function sessionId(value: unknown): SessionId | null {
  return positive(value) ? (value as SessionId) : null;
}
export function revisionId(value: unknown): RevisionId | null {
  return positive(value) ? (value as RevisionId) : null;
}

/** A nonnegative safe integer: a byte count, an offset or a monotonic time in milliseconds. */
export function isCount(value: unknown): value is number {
  return typeof value === 'number' && Number.isSafeInteger(value) && value >= 0;
}

/** Why the residency owner refused or stopped an operation. A fixed union. */
export type ResidencyReason =
  | 'invalid-argument'
  | 'invalid-profile'
  | 'profile-raises-limit'
  | 'duplicate-session'
  | 'unknown-session'
  | 'session-busy'
  | 'not-resident'
  | 'capacity'
  | 'active-storage-capacity'
  | 'idle-storage-capacity'
  | 'work-limit'
  | 'pin-limit'
  | 'save-too-large'
  | 'save-queue-full'
  | 'stale-lease'
  | 'handle-revoked'
  | 'region-full'
  | 'read-outside-region'
  | 'chunk-too-large'
  | 'store-failed'
  | 'checkpoint-failed'
  | 'checkpoint-invalid'
  | 'checkpoint-too-large'
  | 'transfer-verify-failed'
  | 'launch-failed'
  | 'isolation-unverified'
  | 'exit-unconfirmed'
  | 'handoff-failed'
  | 'worker-lost'
  | 'quarantined'
  | 'closed'
  | 'reentrant';

/** A tagged result. A refusal never carries an identity or workbook data. */
export type ResidencyResult<T> =
  | { readonly ok: true; readonly action: number; readonly value: T }
  | { readonly ok: false; readonly action: number; readonly reason: ResidencyReason };

/**
 * The ordered steps that the owner records for each action. The parent joins them to its own
 * records through the run-local action ordinal.
 */
export type ResidencyStep =
  | 'activate-begin'
  | 'evict-begin'
  | 'idle-reserved'
  | 'checkpoint-durable'
  | 'checkpoint-rolled-back'
  | 'transfer-verified'
  | 'exit-requested'
  | 'worker-reclaimed'
  | 'active-released'
  | 'idle-released'
  | 'slot-released'
  | 'active-reserved'
  | 'slot-reserved'
  | 'launch-begin'
  | 'launched'
  | 'restore-verified'
  | 'handoff-confirmed'
  | 'save-queued'
  | 'save-acquired'
  | 'save-released'
  | 'worker-lost'
  | 'worker-discarded'
  | 'refused'
  | 'completed';

/** The phase of a session. Each phase holds a fixed set of resources (see `manager.ts`). */
export type SessionPhase =
  | 'activating'
  | 'resident'
  | 'evicting'
  | 'stored'
  | 'restoring'
  | 'detached'
  | 'reclaiming'
  | 'closing';
