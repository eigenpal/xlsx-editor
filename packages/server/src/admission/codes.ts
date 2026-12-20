/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Fixed code unions and checked values for admission. Every code is a closed union, so a counter
 * or a record never carries free text, an identifier or a value from a request.
 */

/** Why admission refused a request. Each code names the limiting resource. */
export const REFUSAL_REASONS = [
  'invalid-request',
  'metadata-too-large',
  'isolation-unproven',
  'worker-unknown',
  'worker-draining',
  'session-lanes',
  'calculation-global',
  'calculation-tenant',
  'workbook-pending',
  'edit-batches',
  'edit-bytes',
  'memory-soft-limit',
  'memory-unmeasured',
  'cpu-budget',
  'elapsed-budget',
  'attempts',
  'quarantined',
  'retry-rate',
  'request-reused',
  'request-expired',
  'duplicate-request',
  'stale-revision',
  'scope-conflict',
  'contributors',
  'ledger-full',
  'effects-backlog',
  'arithmetic',
] as const;
export type RefusalReason = (typeof REFUSAL_REASONS)[number];

/**
 * Why admission asks a running job to stop. `preempted`: the supervisor stopped a calculation so
 * that edits can run. It is no fault, no attempt and no retry incident, but its CPU stays charged.
 */
export const CANCEL_REASONS = [
  'client',
  'superseded',
  'preempted',
  'cpu-budget',
  'elapsed-budget',
] as const;
export type CancelReason = (typeof CANCEL_REASONS)[number];

/**
 * How a job ended. `lost` means a worker exit without proof of a limit event. `quarantined` and
 * `budget-exhausted` end a queued job whose input failed or used its budget while it waited.
 */
export const END_CAUSES = [
  'completed',
  'refused',
  'failed',
  'cancelled',
  'expired',
  'lost',
  'memory-limit',
  'cpu-limit',
  'pids-limit',
  'terminated',
  'quarantined',
  'budget-exhausted',
] as const;
export type EndCause = (typeof END_CAUSES)[number];

/** The last phase that the worker confirmed for a job. */
export const JOB_PHASES = [
  'queued',
  'staging',
  'validating',
  'calculating',
  'serializing',
  'publishing',
] as const;
export type JobPhase = (typeof JOB_PHASES)[number];

export type QueueKind = 'calculation' | 'edit';

/**
 * Who supplied the work. The supervisor sets this from its own composition, never from a client
 * field. `trusted-synthetic` is for generated test jobs only. `untrusted` work needs proven hard
 * isolation on its worker. No other value exists, and no option turns the check off.
 */
export type WorkTrust = 'untrusted' | 'trusted-synthetic';

/** The independent limit event that isolation observed for a lost worker, if any. */
export type LimitEvent = 'none' | 'memory' | 'cpu' | 'pids' | 'elapsed';

export function isPositiveId(value: unknown): value is number {
  return typeof value === 'number' && Number.isSafeInteger(value) && value > 0;
}

export function isCount(value: unknown): value is number {
  return typeof value === 'number' && Number.isSafeInteger(value) && value >= 0;
}

/** Adds two counts. Returns `undefined` when the sum is not a safe integer. */
export function checkedAdd(a: number, b: number): number | undefined {
  const sum = a + b;
  return Number.isSafeInteger(sum) ? sum : undefined;
}

/** Adds two counts and stops at the largest safe integer. */
export function saturatingAdd(a: number, b: number): number {
  const sum = a + b;
  return sum > Number.MAX_SAFE_INTEGER ? Number.MAX_SAFE_INTEGER : sum;
}
