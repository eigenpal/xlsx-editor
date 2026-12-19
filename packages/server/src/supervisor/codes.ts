/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Fixed codes of the production supervisor (server-workbook-calculation task 1.3, design
 * section 6). ECMA-376 is silent on scheduling, transport and budgets: design section 1 makes
 * them project decisions. Every code is a closed union, so a record or a counter never carries
 * free text, an identifier or a value from a request. This module imports nothing, because the
 * worker capsule bundle includes it.
 */

/** A tagged result. */
export type Result<T, R extends string> =
  { readonly ok: true; readonly value: T } | { readonly ok: false; readonly reason: R };

/**
 * The fixed command catalog. A client chooses only a kind. The supervisor derives the queue,
 * the channel, the scope and the memory estimate from the catalog, never from a client field.
 *
 * - `echo`: an edit-lane job. The worker returns its body unchanged. A bounded probe of the
 *   upload path, the reply path and ordering.
 * - `compute`: a calculation-lane job without a body. The worker runs its trusted `compute`
 *   callback. No workbook feature exists yet.
 * - `checkpoint`, `restore`: maintenance operations. Only residency hooks start them.
 */
export const COMMAND_KINDS = ['echo', 'compute', 'checkpoint', 'restore'] as const;
export type CommandKind = (typeof COMMAND_KINDS)[number];

/** Commands that a client can submit. */
export type ClientCommandKind = Extract<CommandKind, 'echo' | 'compute'>;

/** Why the supervisor refused a request or an activation. */
export const SUPERVISOR_REFUSALS = [
  'invalid-command',
  'closed',
  'session-unknown',
  'session-busy',
  'not-resident',
  'key-mismatch',
  'session-expired',
  'body-too-large',
  'work-limit',
  'admission',
  'residency',
] as const;
export type SupervisorRefusal = (typeof SUPERVISOR_REFUSALS)[number];

/** Why the supervisor could not compose. Nothing started. */
export const COMPOSE_FAULTS = [
  'options-invalid',
  'admission-limits',
  'residency-profile',
  'transport-limits',
  'limits-inconsistent',
  'executor-not-open',
] as const;
export type ComposeFault = (typeof COMPOSE_FAULTS)[number];

/** Status of a reply from the worker capsule. */
export const REPLY_STATUSES = ['ok', 'refused', 'failed'] as const;
export type ReplyStatus = (typeof REPLY_STATUSES)[number];

/** Why the worker capsule refused or failed a command. */
export const REPLY_REASONS = [
  'none',
  'unsupported',
  'invalid',
  'too-large',
  'cancelled',
  'handler-failed',
  'no-operation',
] as const;
export type ReplyReason = (typeof REPLY_REASONS)[number];

/**
 * How one supervised operation ended, after the supervisor joined the executor scope, the
 * transport exchange and the reply. `killed` and `worker-lost` end through the worker loss path.
 */
export const OPERATION_ENDS = [
  'completed',
  'refused',
  'failed',
  'cancelled',
  'killed',
  'worker-lost',
  'not-started',
] as const;
export type OperationEnd = (typeof OPERATION_ENDS)[number];

/** Why a resident worker left the supervisor. */
export const RETIRE_CAUSES = [
  'evict',
  'close',
  'isolation-unverified',
  'launch-failed',
  'lost',
  'connection-closed',
  'terminate',
  'shutdown',
] as const;
export type RetireCause = (typeof RETIRE_CAUSES)[number];

export function isPositiveId(value: unknown): value is number {
  return typeof value === 'number' && Number.isSafeInteger(value) && value > 0;
}

export function isCount(value: unknown): value is number {
  return typeof value === 'number' && Number.isSafeInteger(value) && value >= 0;
}

/** A record with one zero counter for each code. */
export function zeroCounts<K extends string>(codes: readonly K[]): Record<K, number> {
  const out = Object.create(null) as Record<K, number>;
  for (const code of codes) out[code] = 0;
  return out;
}

/** Adds and stops at the largest safe integer. */
export function saturatingAdd(a: number, b: number): number {
  const sum = a + b;
  return sum > Number.MAX_SAFE_INTEGER ? Number.MAX_SAFE_INTEGER : sum;
}
