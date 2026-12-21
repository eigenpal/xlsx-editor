/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The admission side of the isolation rule (design section 6: "Refuse untrusted jobs when hard
 * isolation is unavailable", and validation.md, "Checks to add before release"). The isolation
 * component reads the effective limits from outside the worker group and reports them here. This
 * file only checks that report against the profile. It has no switch that skips the check.
 */
import { isCount, isPositiveId } from './codes';
import type { AdmissionLimits } from './limits';

/** validation.md: `pids.max=64` before launch. */
export const WORKER_PIDS_MAX = 64;

/** The effective hard profile of one launched worker, as isolation read it before the release. */
export interface ProvenIsolation {
  readonly kind: 'proven';
  readonly memoryMaxBytes: number;
  readonly swapMaxBytes: number;
  readonly cpuQuotaMicros: number;
  readonly cpuPeriodMicros: number;
  readonly pidsMax: number;
  /** The worker group is separate from the supervisor and from every other worker group. */
  readonly separateGroups: boolean;
  readonly networkDenied: boolean;
  readonly childCreationDenied: boolean;
}

export type IsolationEvidence = { readonly kind: 'absent' } | ProvenIsolation;

export type IsolationFault =
  'absent' | 'memory' | 'swap' | 'cpu' | 'pids' | 'groups' | 'network' | 'children';

/** Returns the first fault, or `undefined` when the evidence proves the hard profile. */
export function isolationFault(
  evidence: IsolationEvidence,
  limits: AdmissionLimits
): IsolationFault | undefined {
  if (evidence.kind !== 'proven') return 'absent';
  if (
    !isPositiveId(evidence.memoryMaxBytes) ||
    evidence.memoryMaxBytes > limits.workerHardMemoryBytes
  ) {
    return 'memory';
  }
  if (evidence.swapMaxBytes !== 0) return 'swap';
  if (
    !isPositiveId(evidence.cpuQuotaMicros) ||
    !isPositiveId(evidence.cpuPeriodMicros) ||
    evidence.cpuQuotaMicros > evidence.cpuPeriodMicros
  ) {
    return 'cpu';
  }
  if (!isCount(evidence.pidsMax) || evidence.pidsMax === 0 || evidence.pidsMax > WORKER_PIDS_MAX) {
    return 'pids';
  }
  if (evidence.separateGroups !== true) return 'groups';
  if (evidence.networkDenied !== true) return 'network';
  if (evidence.childCreationDenied !== true) return 'children';
  return undefined;
}
