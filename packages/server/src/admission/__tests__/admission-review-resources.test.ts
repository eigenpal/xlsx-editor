/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Regression cases for the second admission review (server-workbook-calculation task 1.3, design
// section 6): order-independent memory, per-session drain, metered merges, refusals that change
// nothing, terminal refusals, the CPU limit at its exact value, the effect backlog, progress and
// pins. Synthetic metadata and a manual clock only. Each case has a control.
import { describe, expect, test } from 'bun:test';
import type { AdmissionEffect, AdmissionRequest } from '../controller-types';
import { AdmissionController } from '../controller';
import { type AdmissionLimits, resolveAdmissionLimits } from '../limits';
import { MIB, ManualClock, PROVEN, calc, edit } from './admission-fixtures';

function setup(lower: Partial<Record<keyof AdmissionLimits, number>> = {}, measuredMiB = 0) {
  const resolved = resolveAdmissionLimits(lower);
  if (!resolved.ok) throw new Error(resolved.reason);
  const clock = new ManualClock();
  const admission = new AdmissionController({ clock, limits: resolved.limits });
  admission.registerWorker(1, PROVEN);
  admission.observeMemory(1, { measuredBytes: measuredMiB * MIB, heapBytes: 0 });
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
const reason = (result: { ok: boolean; reason?: string }): string =>
  result.ok ? 'ok' : (result.reason ?? 'none');

describe('memory', () => {
  test('the order of resident and job reservations does not change the decision', () => {
    const outcomes: string[][] = [];
    for (const order of ['resident-first', 'job-first', 'two-residents', 'two-jobs']) {
      const { admission } = setup({}, 600);
      const resident = (session: number) =>
        reason(admission.reserveResident(1, session, 100 * MIB, 'untrusted'));
      const job = (session: number) =>
        reason(
          admission.submit(calc({ ...U, memoryBytes: 100 * MIB, session, workbook: session }))
        );
      if (order === 'resident-first') outcomes.push([resident(1), job(1)]);
      if (order === 'job-first') outcomes.push([job(1), resident(1)]);
      if (order === 'two-residents') outcomes.push([resident(1), resident(2)]);
      if (order === 'two-jobs') outcomes.push([job(1), job(2)]);
    }
    for (const pair of outcomes) expect(pair).toEqual(['ok', 'memory-soft-limit']);
  });

  test('an unconfirmed resident reservation counts once, not as a sample too', () => {
    const { admission } = setup({}, 0);
    admission.reserveResident(1, 1, 500 * MIB, 'untrusted');
    // 0 sampled + 500 unconfirmed + 200 + 48 reserves = 748.
    expect(admission.submit(calc({ ...U, memoryBytes: 200 * MIB })).ok).toBe(true);
  });

  test('a confirmed resident reservation counts inside the sample, not on top of it', () => {
    const { admission } = setup({}, 600);
    admission.reserveResident(1, 1, 100 * MIB, 'untrusted');
    expect(admission.confirmResident(1, 1)).toBe(true);
    // 600 sampled covers the 100 confirmed. 600 + 100 + 48 reserves = 748.
    expect(admission.submit(calc({ ...U, memoryBytes: 100 * MIB })).ok).toBe(true);
    // A change makes the reservation unconfirmed again.
    expect(admission.reserveResident(1, 1, 101 * MIB, 'untrusted')).toMatchObject({
      reason: 'memory-soft-limit',
    });
    expect(admission.confirmResident(1, 9)).toBe(false);
  });

  for (const state of ['drain', 'terminate'] as const) {
    test(`a ${state} worker refuses a new resident session and growth of one session`, () => {
      const { clock, admission } = setup();
      admission.reserveResident(1, 1, 16 * MIB, 'untrusted');
      if (state === 'drain') admission.drainWorker(1);
      else {
        const job = admitted(admission, calc()).job;
        admission.dispatch();
        admission.cancel(job);
        clock.advance(250);
        expect(ofKind(admission.tick(), 'terminate')).toHaveLength(1);
      }
      expect(admission.reserveResident(1, 2, 8 * MIB, 'untrusted')).toMatchObject({
        reason: 'worker-draining',
      });
      expect(admission.reserveResident(1, 1, 20 * MIB, 'untrusted')).toMatchObject({
        reason: 'worker-draining',
      });
      // Control: a reduction always succeeds.
      expect(admission.reserveResident(1, 1, 8 * MIB, 'untrusted')).toEqual({ ok: true });
    });
  }

  for (const mode of ['pending', 'running'] as const) {
    test(`a request that joins a ${mode} run reserves its own memory first`, () => {
      const { admission } = setup();
      const first = admitted(admission, calc(U));
      if (mode === 'running') admission.dispatch();
      expect(admission.submit(calc({ ...U, request: 2, memoryBytes: 800 * MIB }))).toMatchObject({
        reason: 'memory-soft-limit',
      });
      expect(admission.counters().gauges.reservedBytes).toBe(MIB);
      expect(admitted(admission, calc({ ...U, request: 3, memoryBytes: 100 * MIB }))).toMatchObject(
        { outcome: 'coalesced', job: first.job }
      );
      expect(admission.counters().gauges.reservedBytes).toBe(100 * MIB);
    });
  }
});

describe('refusals change nothing', () => {
  test('a merge refused by the identity ledger keeps the reservation', () => {
    const { admission } = setup({
      requestLinks: 10,
      contributorsPerJob: 2,
      editBatchesPerSession: 6,
    });
    for (let request = 11; request < 20; request += 1) {
      const job = admitted(admission, edit({ request })).job;
      admission.dispatch();
      admission.finish(job, 1, { outcome: 'completed', cpuMicros: 1 });
    }
    admitted(admission, calc({ request: 20 }));
    expect(admission.submit(calc({ request: 5, memoryBytes: 700 * MIB }))).toMatchObject({
      reason: 'request-expired',
    });
    expect(admission.counters().gauges.reservedBytes).toBe(MIB);
    expect(admission.submit(edit({ request: 21, memoryBytes: 100 * MIB })).ok).toBe(true);
  });

  test('a merge refused for memory evicts no charged revision', () => {
    const { admission } = setup({ inputEntries: 2 });
    const done = admitted(admission, calc()).job;
    admission.dispatch();
    admission.finish(done, 1, { outcome: 'failed', cpuMicros: 1 });
    const active = admitted(admission, calc({ request: 2, revision: 2 })).job;
    expect(
      admission.submit(calc({ request: 3, revision: 3, memoryBytes: 800 * MIB }))
    ).toMatchObject({ reason: 'memory-soft-limit' });
    admission.cancel(active);
    expect(admitted(admission, calc())).toMatchObject({ outcome: 'queued', attempt: 2 });
  });

  test('a refused new job creates no ledger, session or input', () => {
    const { admission } = setup({}, 760);
    expect(admission.submit(calc({ tenant: 5, workbook: 5, session: 5 }))).toMatchObject({
      reason: 'memory-soft-limit',
    });
    expect(admission.sizes()).toMatchObject({ ledgers: 0, sessions: 0, inputs: 0, owners: 0 });
  });
});

describe('metering and limits', () => {
  test('every merged request counts toward the tenant and global request limits', () => {
    const { admission } = setup({ calculationGlobal: 6 });
    const accepted = [0, 0, 0];
    for (let tenant = 1; tenant <= 2; tenant += 1) {
      for (let request = 1; request <= 12; request += 1) {
        const result = admission.submit(
          calc({ tenant, workbook: tenant, session: tenant, request })
        );
        if (result.ok) accepted[tenant] = (accepted[tenant] ?? 0) + 1;
      }
    }
    expect(accepted.slice(1)).toEqual([4, 2]);
    expect(admission.submit(calc({ tenant: 3, workbook: 3, session: 3 }))).toMatchObject({
      reason: 'calculation-global',
    });
    expect(admission.counters().peaks.calculationRequests).toBe(6);
  });

  test('a retry that joins a run takes a retry token too', () => {
    const { admission } = setup({ retryBurst: 1 });
    for (const request of [1, 2]) {
      const job = admitted(admission, calc({ request, revision: request })).job;
      admission.cancel(job);
    }
    expect(admitted(admission, calc({ request: 1, revision: 1 })).outcome).toBe('queued');
    expect(admission.submit(calc({ request: 2, revision: 2 }))).toMatchObject({
      reason: 'retry-rate',
    });
    expect(admission.counters().events.retries).toBe(1);
  });

  test('reserves can only rise; the other limits can only fall', () => {
    expect(resolveAdmissionLimits({ calibrationReserveBytes: 1 })).toMatchObject({
      reason: 'looser-than-profile',
    });
    expect(resolveAdmissionLimits({ editReserveBytes: 1 })).toMatchObject({
      reason: 'looser-than-profile',
    });
    expect(resolveAdmissionLimits({ calibrationReserveBytes: 64 * MIB }).ok).toBe(true);
    expect(
      resolveAdmissionLimits({ contributorsPerJob: 4, calculationPerTenant: 3 })
    ).toMatchObject({ reason: 'inconsistent', limit: 'contributorsPerJob' });
    expect(resolveAdmissionLimits({ workbookLedgers: 4 })).toMatchObject({
      reason: 'inconsistent',
      limit: 'ledgersPerTenant',
    });
  });

  test('the effect backlog is bounded and nothing is lost', () => {
    const { clock, admission } = setup({ pendingEffects: 4 });
    let accepted = 0;
    for (let request = 1; request <= 10; request += 1) {
      if (admission.submit(calc({ request, revision: request })).ok) accepted += 1;
      clock.advance(10_001);
    }
    expect(admission.submit(calc({ request: 11, revision: 11 }))).toMatchObject({
      reason: 'effects-backlog',
    });
    const ended = ofKind(admission.tick(), 'ended');
    expect(ended.length).toBe(admission.counters().ends.expired);
    expect(ended.length).toBe(accepted);
    expect(admission.submit(calc({ request: 12, revision: 12 })).ok).toBe(true);
  });
});

describe('outcomes, progress and pins', () => {
  test('a final CPU reading at exactly the budget cancels like progress does', () => {
    for (const withProgress of [false, true]) {
      const { admission } = setup();
      const job = admitted(admission, calc()).job;
      admission.dispatch();
      if (withProgress) admission.progress(job, 1, { phase: 'calculating', cpuMicros: 30_000_000 });
      const ended = admission.finish(job, 1, { outcome: 'completed', cpuMicros: 30_000_000 });
      expect(ofKind(ended.effects, 'ended')).toMatchObject([
        { cause: 'cancelled', invalidationsRetained: true },
      ]);
    }
    const { admission } = setup();
    const job = admitted(admission, calc()).job;
    admission.dispatch();
    const ended = admission.finish(job, 1, { outcome: 'completed', cpuMicros: 29_999_999 });
    expect(ofKind(ended.effects, 'ended')).toMatchObject([{ cause: 'completed' }]);
  });

  test('a refusal is final for its request and keeps its CPU charged', () => {
    const { admission } = setup();
    const job = admitted(admission, calc()).job;
    admission.dispatch();
    admission.finish(job, 1, { outcome: 'refused', cpuMicros: 29_000_000 });
    expect(admission.submit(calc())).toMatchObject({ reason: 'duplicate-request' });
    admitted(admission, calc({ request: 2 }));
    expect(ofKind(admission.dispatch(), 'start')).toMatchObject([
      { attempt: 1, cpuRemainingMicros: 1_000_000 },
    ]);
  });

  test('an over-budget refused edit cannot restart with a fresh budget', () => {
    const { admission } = setup();
    const job = admitted(admission, edit()).job;
    admission.dispatch();
    admission.finish(job, 1, { outcome: 'refused', cpuMicros: 30_000_001 });
    expect(admission.submit(edit())).toMatchObject({ reason: 'duplicate-request' });
    expect(admission.submit(edit({ request: 2 }))).toMatchObject({ reason: 'cpu-budget' });
    // Control: the next base revision has its own budget.
    expect(admission.submit(edit({ request: 3, revision: 2 })).ok).toBe(true);
  });

  test('stale and stopped progress is not forwarded and uses no rate token', () => {
    const { admission } = setup({ progressBurst: 1 });
    const job = admitted(admission, calc()).job;
    admission.dispatch();
    expect(admission.progress(job, 1, { phase: 'publishing', cpuMicros: 800 })).toMatchObject({
      forward: true,
    });
    const other = admitted(admission, calc({ session: 2, workbook: 2, request: 1 }));
    expect(other.ok).toBe(true);
    expect(admission.progress(job, 1, { phase: 'staging', cpuMicros: 900 })).toMatchObject({
      forward: false,
    });
    expect(admission.progress(job, 1, { phase: 'publishing', cpuMicros: 10 })).toMatchObject({
      forward: false,
    });
    admission.cancel(job);
    expect(admission.progress(job, 1, { phase: 'publishing', cpuMicros: 900 })).toMatchObject({
      forward: false,
    });
  });

  test('a full hold count drops the slowest reader layer for a publication', () => {
    for (const holder of ['reader', 'save', 'publication'] as const) {
      const { admission } = setup();
      for (let hold = 1; hold <= 8; hold += 1) {
        const pin = admission.pin(
          1,
          { session: 1, generation: 1, revision: hold < 5 ? 1 : 2 },
          holder
        );
        expect(pin.ok).toBe(true);
      }
      const third = admission.pin(1, { session: 1, generation: 1, revision: 3 }, 'publication');
      if (holder === 'reader') expect(third).toMatchObject({ ok: true, dropped: [1, 2, 3, 4] });
      else expect(third).toEqual({ ok: false, reason: 'pins' });
      expect(admission.counters().gauges.pinnedLayers).toBe(2);
    }
  });

  test('a cancel acknowledgement after the deadline terminates, whatever the call order', () => {
    for (const tickFirst of [true, false]) {
      const { clock, admission } = setup();
      const job = admitted(admission, calc()).job;
      admission.dispatch();
      admission.cancel(job);
      clock.advance(251);
      const effects = [
        ...(tickFirst ? admission.tick() : []),
        ...admission.finish(job, 1, { outcome: 'cancelled', cpuMicros: 99 }).effects,
        ...admission.tick(),
      ];
      expect(ofKind(effects, 'terminate')).toEqual([
        { kind: 'terminate', worker: 1, reason: 'cancel-timeout' },
      ]);
    }
    // Control: an acknowledgement before the deadline terminates nothing.
    const { clock, admission } = setup();
    const job = admitted(admission, calc()).job;
    admission.dispatch();
    admission.cancel(job);
    clock.advance(249);
    const effects = admission.finish(job, 1, { outcome: 'cancelled', cpuMicros: 99 }).effects;
    expect(ofKind([...effects, ...admission.tick()], 'terminate')).toEqual([]);
  });
});
