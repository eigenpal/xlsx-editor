/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Admission limits follow design section 6. Trusted configuration can only lower them.
import { describe, expect, test } from 'bun:test';
import { ADMISSION_PROFILE, resolveAdmissionLimits } from '../limits';

describe('resolveAdmissionLimits', () => {
  test('the profile carries the design section 6 values', () => {
    expect(ADMISSION_PROFILE.calculationGlobal).toBe(32);
    expect(ADMISSION_PROFILE.calculationPerTenant).toBe(4);
    expect(ADMISSION_PROFILE.metadataBytes).toBe(64 * 1024);
    expect(ADMISSION_PROFILE.editBatchesPerSession).toBe(8);
    expect(ADMISSION_PROFILE.editBytesPerSession).toBe(512 * 1024);
    expect(ADMISSION_PROFILE.workerSoftMemoryBytes).toBe(768 * 1024 * 1024);
    expect(ADMISSION_PROFILE.workerHardMemoryBytes).toBe(1024 * 1024 * 1024);
    expect(ADMISSION_PROFILE.pinsPerWorker).toBe(2);
    expect(ADMISSION_PROFILE.jobCpuMicros).toBe(30_000_000);
    expect(ADMISSION_PROFILE.jobElapsedMs).toBe(60_000);
    expect(ADMISSION_PROFILE.queueExpiryMs).toBe(10_000);
    expect(ADMISSION_PROFILE.cancelAckMs).toBe(250);
    expect(ADMISSION_PROFILE.workers).toBe(2);
    expect(Object.isFrozen(ADMISSION_PROFILE)).toBe(true);
  });

  test('a lower value applies and the rest stay at the profile', () => {
    const result = resolveAdmissionLimits({ calculationGlobal: 8, queueExpiryMs: 500 });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.limits.calculationGlobal).toBe(8);
    expect(result.limits.queueExpiryMs).toBe(500);
    expect(result.limits.calculationPerTenant).toBe(4);
  });

  test('a higher value is refused, never clamped', () => {
    expect(resolveAdmissionLimits({ calculationGlobal: 33 })).toEqual({
      ok: false,
      reason: 'looser-than-profile',
      limit: 'calculationGlobal',
    });
  });

  test('a refill interval can only grow, because a longer interval is a lower rate', () => {
    expect(resolveAdmissionLimits({ retryRefillMs: 2_000 }).ok).toBe(true);
    expect(resolveAdmissionLimits({ retryRefillMs: 10 })).toMatchObject({
      reason: 'looser-than-profile',
    });
  });

  test('unknown, prototype and malformed keys are refused', () => {
    expect(resolveAdmissionLimits({ ['__proto__' as 'workers']: 1 })).toMatchObject({
      reason: 'unknown-limit',
    });
    expect(resolveAdmissionLimits({ ['bogus' as 'workers']: 1 })).toMatchObject({
      reason: 'unknown-limit',
    });
    expect(resolveAdmissionLimits({ workers: 0 })).toMatchObject({
      reason: 'not-positive-integer',
    });
    expect(resolveAdmissionLimits({ workers: 1.5 })).toMatchObject({
      reason: 'not-positive-integer',
    });
    expect(resolveAdmissionLimits({ workers: Number.NaN })).toMatchObject({
      reason: 'not-positive-integer',
    });
  });

  test('a lowered set that contradicts itself is refused', () => {
    expect(resolveAdmissionLimits({ calculationGlobal: 2 })).toMatchObject({
      reason: 'inconsistent',
      limit: 'calculationPerTenant',
    });
    expect(resolveAdmissionLimits({ editBatchesPerSession: 4 })).toMatchObject({
      reason: 'inconsistent',
      limit: 'editPauseBatches',
    });
    expect(resolveAdmissionLimits({ workerSoftMemoryBytes: 40 * 1024 * 1024 })).toMatchObject({
      reason: 'inconsistent',
    });
  });
});
