/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The isolation proof of one released worker (server-workbook-calculation, design section 6:
 * "Refuse untrusted jobs when hard isolation is unavailable").
 *
 * Only the release barrier issues a proof, after every outside check passed. The values are the
 * readings of the worker group. Each `true` field stands for checks that passed, not for a caller
 * statement: `separateGroups` for the process group and supervisor separation checks,
 * `networkDenied` for the container network check on a verified rootless runtime, and
 * `childCreationDenied` for the pinned compatible system call profile with the permission model
 * and the task limit. A proof is live while its worker is released and running. `isExecutorProof`
 * accepts only a live proof object issued here: a copy, a forged object or a proof of a stopped
 * or lost worker fails.
 */

/** The shape that admission checks. Structurally equal to its `ProvenIsolation`. */
export interface ProvenIsolation {
  readonly kind: 'proven';
  readonly memoryMaxBytes: number;
  readonly swapMaxBytes: number;
  readonly cpuQuotaMicros: number;
  readonly cpuPeriodMicros: number;
  readonly pidsMax: number;
  readonly separateGroups: boolean;
  readonly networkDenied: boolean;
  readonly childCreationDenied: boolean;
}

/** Outside readings of the worker group, taken by the release barrier. */
export interface GroupReadings {
  readonly memoryMaxBytes: number;
  readonly swapMaxBytes: number;
  readonly cpuQuotaMicros: number;
  readonly cpuPeriodMicros: number;
  readonly pidsMax: number;
}

const live = new WeakSet<object>();

/** Issue a proof. Call only from the release barrier, after every check passed. */
export function issueProof(r: GroupReadings): ProvenIsolation {
  const proof: ProvenIsolation = Object.freeze({
    kind: 'proven',
    memoryMaxBytes: r.memoryMaxBytes,
    swapMaxBytes: r.swapMaxBytes,
    cpuQuotaMicros: r.cpuQuotaMicros,
    cpuPeriodMicros: r.cpuPeriodMicros,
    pidsMax: r.pidsMax,
    separateGroups: true,
    networkDenied: true,
    childCreationDenied: true,
  });
  live.add(proof);
  return proof;
}

/** The worker stopped, was killed or was lost: its proof is no longer live. */
export function revokeProof(proof: ProvenIsolation | null): void {
  if (proof !== null) live.delete(proof);
}

/** `true` only for a live proof object that this module issued. */
export function isExecutorProof(value: unknown): value is ProvenIsolation {
  return typeof value === 'object' && value !== null && live.has(value);
}
