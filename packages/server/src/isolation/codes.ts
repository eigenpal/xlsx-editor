/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Fixed reason codes and the tagged result of the Linux executor (server-workbook-calculation,
 * design section 6, and diagnostics.md). Every code is a member of a closed union, so a
 * diagnostic cannot carry a path, an identifier, worker output or workbook data.
 */

export type Result<T, R extends string> =
  { readonly ok: true; readonly value: T } | { readonly ok: false; readonly reason: R };

export const ok = <T>(value: T): { readonly ok: true; readonly value: T } => ({ ok: true, value });
export const err = <R extends string>(reason: R): { readonly ok: false; readonly reason: R } => ({
  ok: false,
  reason,
});

/** Why the executor refused to launch or release a worker. Nothing ran in the worker. */
export const REFUSAL_CODES = [
  'isolation-unverified',
  'config-invalid',
  'environment-unavailable',
  'cgroup-unavailable',
  'controllers-missing',
  'envelope-mismatch',
  'supervisor-not-separate',
  'image-mismatch',
  'seccomp-incompatible',
  'payload-mismatch',
  'namespace-in-use',
  'worker-slots-full',
  'job-invalid',
  'executor-closed',
  'slice-failed',
  'create-failed',
  'launch-config-mismatch',
  'attach-failed',
  'gate-not-ready',
  'effective-limits-mismatch',
  'group-mismatch',
  'oom-group-unset',
  'launch-timeout',
] as const;
export type RefusalCode = (typeof REFUSAL_CODES)[number];

/**
 * Why a released worker stopped. `memory-limit` needs an increase of `oom_kill` in the worker
 * group, read from outside the worker. A lost process alone proves no cause: it is `worker-lost`.
 */
export const EXIT_ATTRIBUTIONS = [
  'completed',
  'failed',
  'cancelled',
  'closed',
  'memory-limit',
  'cpu-budget',
  'elapsed-budget',
  'cancel-timeout',
  'protocol-violation',
  'observation-lost',
  'idle-expired',
  'resident-cpu',
  'resident-lifetime',
  'worker-lost',
] as const;
export type ExitAttribution = (typeof EXIT_ATTRIBUTIONS)[number];

/** Why the supervisor wrote `cgroup.kill`. Each one is a supervisor decision, not a worker report. */
export const KILL_REASONS = [
  'cpu-budget',
  'elapsed-budget',
  'cancel-timeout',
  'protocol-violation',
  'launch-refused',
  'launch-timeout',
  'closed',
  'observation-lost',
  'idle-expired',
  'resident-cpu',
  'resident-lifetime',
] as const;
export type KillReason = (typeof KILL_REASONS)[number];

/** The phases that a worker can confirm, in order. The supervisor keeps the last one confirmed. */
export const WORKER_PHASES = [
  'none',
  'ready',
  'released',
  'loaded',
  'working',
  'finishing',
] as const;
export type WorkerPhase = (typeof WORKER_PHASES)[number];

/** The supervisor's own state for one worker. Terminal states release the slot only after cleanup. */
export const RUN_STATES = [
  'launching',
  'verifying',
  'released',
  'stopping',
  'exited',
  'cleaned',
  'quarantined',
  'refused',
] as const;
export type RunState = (typeof RUN_STATES)[number];

/** The result of verified cleanup for one worker. */
export const CLEANUP_CODES = [
  'pending',
  'verified',
  'container-remains',
  'group-remains',
  'host-error',
] as const;
export type CleanupCode = (typeof CLEANUP_CODES)[number];

/** Problems that the startup reaper reports. It acts only inside its own namespace. */
export const REAP_CODES = ['clean', 'host-error', 'leftovers'] as const;
export type ReapCode = (typeof REAP_CODES)[number];

/** A record with one zero counter for each member of a code list. */
export function zeroCounts<K extends string>(codes: readonly K[]): Record<K, number> {
  const out = Object.create(null) as Record<K, number>;
  for (const code of codes) out[code] = 0;
  return out;
}

/** Why a resident worker refused to begin an operation. Nothing was sent to the worker. */
export const OPERATION_REFUSALS = [
  'not-ready',
  'not-idle',
  'ended',
  'job-invalid',
  'job-in-flight',
  'attempt-not-newer',
  'job-ledger-full',
  'job-budget-spent',
  'reading-unavailable',
] as const;
export type OperationRefusal = (typeof OPERATION_REFUSALS)[number];

/**
 * How one operation ended. `budget-exceeded`: the operation broke its CPU, elapsed or cancel
 * budget, and the worker group was killed. `interrupted`: the supervisor stopped the worker for a
 * reason outside the operation (close, idle expiry, resident ceilings). `memory-limit`: the worker
 * group had an `oom_kill` event. `worker-lost`: the worker ended without such evidence.
 */
export const OPERATION_STATUSES = [
  'completed',
  'failed',
  'cancelled',
  'budget-exceeded',
  'interrupted',
  'memory-limit',
  'worker-lost',
] as const;
export type OperationStatus = (typeof OPERATION_STATUSES)[number];

/** Why a resident worker advises a checkpoint and a recycle: it neared a resident ceiling. */
export type RecycleReason = 'resident-cpu' | 'resident-lifetime';

/** Supervisor reasons for a graceful stop of a resident worker. Each is also a kill reason. */
export type ShutdownReason = 'closed' | 'idle-expired' | 'resident-cpu' | 'resident-lifetime';
