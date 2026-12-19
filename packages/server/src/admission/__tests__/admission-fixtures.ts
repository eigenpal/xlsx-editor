/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Small synthetic builders for admission tests: a manual clock, isolation evidence and requests.
import type { AdmissionRequest, MonotonicClock } from '../controller-types';
import type { ProvenIsolation } from '../isolation-gate';

export const MIB = 1024 * 1024;

export class ManualClock implements MonotonicClock {
  #ms: number;
  constructor(startMs = 1_000) {
    this.#ms = startMs;
  }
  nowMs(): number {
    return this.#ms;
  }
  advance(ms: number): void {
    this.#ms += ms;
  }
  set(ms: number): void {
    this.#ms = ms;
  }
}

/** The validation.md profile: 1 GiB, no swap, one core, 64 tasks, separate groups. */
export const PROVEN: ProvenIsolation = Object.freeze({
  kind: 'proven',
  memoryMaxBytes: 1024 * MIB,
  swapMaxBytes: 0,
  cpuQuotaMicros: 100_000,
  cpuPeriodMicros: 100_000,
  pidsMax: 64,
  separateGroups: true,
  networkDenied: true,
  childCreationDenied: true,
});

const BASE: AdmissionRequest = {
  queue: 'calculation',
  trust: 'trusted-synthetic',
  tenant: 1,
  workbook: 1,
  session: 1,
  revision: 1,
  request: 1,
  worker: 1,
  metadataBytes: 128,
  bodyBytes: 0,
  memoryBytes: 1 * MIB,
  scope: 1,
};

export function calc(fields: Partial<AdmissionRequest> = {}): AdmissionRequest {
  return { ...BASE, ...fields, queue: 'calculation', bodyBytes: 0 };
}

export function edit(fields: Partial<AdmissionRequest> = {}): AdmissionRequest {
  return { ...BASE, bodyBytes: 1024, memoryBytes: 64 * 1024, ...fields, queue: 'edit' };
}
