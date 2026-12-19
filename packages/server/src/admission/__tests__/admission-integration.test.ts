/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Integration options for admission (server-workbook-calculation task 1.3, design section 6): a
// memory sample without a heap value, and preemption of a calculation by edits. Synthetic
// metadata and a manual clock only. Each case has a control.
import { describe, expect, test } from 'bun:test';
import type { AdmissionEffect, AdmissionRequest } from '../controller-types';
import { AdmissionController } from '../controller';
import { ADMISSION_PROFILE, type AdmissionLimits, resolveAdmissionLimits } from '../limits';
import { WorkerMemory } from '../memory-budget';
import { MIB, ManualClock, PROVEN, calc, edit } from './admission-fixtures';

function setup(lower: Partial<Record<keyof AdmissionLimits, number>> = {}) {
  const resolved = resolveAdmissionLimits(lower);
  if (!resolved.ok) throw new Error(resolved.reason);
  const clock = new ManualClock();
  const admission = new AdmissionController({ clock, limits: resolved.limits });
  admission.registerWorker(1, PROVEN);
  return { clock, admission };
}

function admitted(admission: AdmissionController, request: AdmissionRequest) {
  const result = admission.submit(request);
  if (!result.ok) throw new Error(`refused: ${result.reason}`);
  return result;
}

const ofKind = <K extends AdmissionEffect['kind']>(effects: readonly AdmissionEffect[], kind: K) =>
  effects.filter((e): e is Extract<AdmissionEffect, { kind: K }> => e.kind === kind);

const U = { trust: 'untrusted' as const };

describe('a memory sample without a heap value', () => {
  test('is accepted and reported as absent, never as zero', () => {
    const memory = new WorkerMemory(ADMISSION_PROFILE, undefined);
    expect(memory.observe({ measuredBytes: 10 * MIB }, 0)).toBe(true);
    expect(memory.view(0)).toMatchObject({ measuredBytes: 10 * MIB, heapBytes: undefined });
    expect('heapBytes' in memory.view(0) && memory.view(0).heapBytes === 0).toBe(false);
    // Control: a reported heap value is kept and can raise the estimate.
    expect(memory.observe({ measuredBytes: 10 * MIB, heapBytes: 740 * MIB }, 1)).toBe(true);
    expect(memory.fits(1 * MIB, 'edit', true, 1)).toMatchObject({ reason: 'memory-soft-limit' });
  });

  test('still needs the outside reading, and refuses a malformed heap value', () => {
    const memory = new WorkerMemory(ADMISSION_PROFILE, undefined);
    expect(memory.observe({ measuredBytes: undefined as unknown as number }, 0)).toBe(false);
    expect(memory.observe({ measuredBytes: 1, heapBytes: -1 }, 0)).toBe(false);
    expect(memory.fits(1, 'edit', true, 0)).toEqual({ ok: false, reason: 'memory-unmeasured' });
  });

  test('admits untrusted work on the outside reading alone, while it is fresh', () => {
    const { clock, admission } = setup();
    expect(admission.observeMemory(1, { measuredBytes: 100 * MIB })).toBe(true);
    expect(admission.submit(calc(U)).ok).toBe(true);
    clock.advance(5_001);
    expect(admission.submit(edit({ ...U, request: 2 }))).toMatchObject({
      reason: 'memory-unmeasured',
    });
    // The outside reading alone still counts: 700 + 1 + 48 reserves fits, 730 + 40 + 48 does not.
    admission.observeMemory(1, { measuredBytes: 730 * MIB });
    expect(admission.submit(calc({ ...U, request: 3, memoryBytes: 40 * MIB }))).toMatchObject({
      reason: 'memory-soft-limit',
    });
  });
});

describe('preemption of a calculation by edits', () => {
  test('stops a running calculation with its own reason and keeps its invalidations', () => {
    const { admission } = setup();
    const job = admitted(admission, calc()).job;
    admission.dispatch();
    admission.progress(job, 1, { phase: 'calculating', cpuMicros: 2_000_000 });
    expect(ofKind(admission.cancel(job, 'preempted').effects, 'cancel')).toMatchObject([
      { reason: 'preempted' },
    ]);
    const ended = admission.finish(job, 1, { outcome: 'completed', cpuMicros: 3_000_000 });
    expect(ofKind(ended.effects, 'ended')).toMatchObject([
      { cause: 'cancelled', invalidationsRetained: true },
    ]);
    expect(admission.records().at(-1)).toMatchObject({
      cause: 'cancelled',
      cancelReason: 'preempted',
      cpuAttemptMicros: 3_000_000,
    });
    const counters = admission.counters();
    expect(counters.cancels.preempted).toBe(1);
    expect(counters.cancels.client).toBe(0);
    expect(counters.ends.lost).toBe(0);
    expect(counters.events.cpuDiscardedMicros).toBe(3_000_000);
  });

  test('charges all CPU, but is no attempt, no retry and no failure', () => {
    const { admission } = setup({ retryBurst: 1 });
    // Use the only retry token on another request first.
    const other = admitted(admission, calc({ request: 9, revision: 9 })).job;
    admission.cancel(other);
    admitted(admission, calc({ request: 9, revision: 9 }));
    admission.cancel(admitted(admission, calc({ request: 9, revision: 9 })).job);

    for (let round = 0; round < 3; round += 1) {
      const job = admitted(admission, calc({ request: 1, revision: 10 }));
      const [start] = ofKind(admission.dispatch(), 'start');
      expect(start).toMatchObject({
        attempt: 1,
        cpuRemainingMicros: 30_000_000 - round * 1_000_000,
      });
      admission.cancel(job.job, 'preempted');
      admission.finish(job.job, 1, { outcome: 'cancelled', cpuMicros: 1_000_000 });
    }
    expect(admission.counters().events.retries).toBe(1);
    expect(admission.counters().events.quarantinedRevisions).toBe(0);
    // Control: a client cancel of the same kind of request needs a retry token.
    const client = admitted(admission, calc({ request: 2, revision: 11 })).job;
    admission.dispatch();
    admission.cancel(client);
    admission.finish(client, 1, { outcome: 'cancelled', cpuMicros: 0 });
    expect(admission.submit(calc({ request: 2, revision: 11 }))).toMatchObject({
      reason: 'retry-rate',
    });
  });

  test('ends a queued calculation now, and does not apply to an edit', () => {
    const { admission } = setup();
    const queued = admitted(admission, calc()).job;
    expect(ofKind(admission.cancel(queued, 'preempted').effects, 'ended')).toMatchObject([
      { cause: 'cancelled', invalidationsRetained: true },
    ]);
    expect(admission.records().at(-1)).toMatchObject({ cancelReason: 'preempted' });
    const change = admitted(admission, edit({ request: 2 })).job;
    expect(admission.cancel(change, 'preempted')).toEqual({ known: true, effects: [] });
    expect(admission.lastConfirmed(change)?.state).toBe('queued');
  });

  test('a late acknowledgement of a preemption still terminates the worker', () => {
    const { clock, admission } = setup();
    const job = admitted(admission, calc()).job;
    admission.dispatch();
    admission.cancel(job, 'preempted');
    clock.advance(250);
    expect(ofKind(admission.tick(), 'terminate')).toHaveLength(1);
  });
});
