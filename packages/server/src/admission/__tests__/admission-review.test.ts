/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Regression cases for admission review findings (server-workbook-calculation task 1.3, design
// section 6): memory against outstanding work, effective limits, attempt identity, stopped runs,
// request identity, shared input budgets, quarantine, scoping, rates and finite bounds.
// Synthetic metadata and a manual clock only. Each case has a control.
import { describe, expect, test } from 'bun:test';
import {
  type AdmissionEffect,
  type AdmissionRequest,
  MAX_CONTENT_CHARS,
} from '../controller-types';
import { AdmissionController } from '../controller';
import { type AdmissionLimits, resolveAdmissionLimits } from '../limits';
import { MIB, ManualClock, PROVEN, calc, edit } from './admission-fixtures';

function setup(
  lower: Partial<Record<keyof AdmissionLimits, number>> = {},
  options: { measuredMiB?: number; hardMiB?: number; workers?: number } = {}
) {
  const resolved = resolveAdmissionLimits(lower);
  if (!resolved.ok) throw new Error(resolved.reason);
  const clock = new ManualClock();
  const admission = new AdmissionController({ clock, limits: resolved.limits });
  for (let worker = 1; worker <= (options.workers ?? 1); worker += 1) {
    admission.registerWorker(worker, {
      ...PROVEN,
      memoryMaxBytes: (options.hardMiB ?? 1024) * MIB,
    });
    admission.observeMemory(worker, {
      measuredBytes: (options.measuredMiB ?? 0) * MIB,
      heapBytes: 0,
    });
  }
  return { clock, admission };
}

function admitted(admission: AdmissionController, request: AdmissionRequest) {
  const result = admission.submit(request);
  if (!result.ok) throw new Error(`refused: ${result.reason}`);
  return result;
}

const ofKind = <K extends AdmissionEffect['kind']>(effects: readonly AdmissionEffect[], kind: K) =>
  effects.filter((e): e is Extract<AdmissionEffect, { kind: K }> => e.kind === kind);

const untrusted = { trust: 'untrusted' as const };

describe('memory', () => {
  test('reservations of queued work add to the sampled usage', () => {
    const { admission } = setup({}, { measuredMiB: 600 });
    admitted(admission, calc({ ...untrusted, memoryBytes: 120 * MIB }));
    // 600 + 120 reserved + 120 + 32 > 768.
    expect(admission.submit(edit({ ...untrusted, request: 2, memoryBytes: 120 * MIB }))).toEqual({
      ok: false,
      reason: 'memory-soft-limit',
    });
    // Control: 600 + 120 + 16 + 32 = 768 fits exactly.
    expect(admission.submit(edit({ ...untrusted, request: 3, memoryBytes: 16 * MIB })).ok).toBe(
      true
    );
  });

  test('the proven hard limit lowers the soft limit', () => {
    const { admission } = setup({}, { measuredMiB: 8, hardMiB: 64 });
    expect(admission.submit(calc({ ...untrusted, memoryBytes: 128 * MIB }))).toMatchObject({
      reason: 'memory-soft-limit',
    });
    // 48 MiB soft: 8 sampled + 8 + 32 calibration fits for an edit.
    expect(admission.submit(edit({ ...untrusted, request: 2, memoryBytes: 8 * MIB })).ok).toBe(
      true
    );
  });

  test('a stale sample or a worker over its soft limit refuses a coalesced request', () => {
    const { clock, admission } = setup();
    admitted(admission, calc(untrusted));
    clock.advance(5_001);
    expect(admission.submit(calc({ ...untrusted, request: 2, revision: 2 }))).toMatchObject({
      reason: 'memory-unmeasured',
    });
    admission.observeMemory(1, { measuredBytes: 800 * MIB, heapBytes: 0 });
    expect(admission.submit(calc({ ...untrusted, request: 3, revision: 3 }))).toMatchObject({
      reason: 'memory-soft-limit',
    });
    admission.observeMemory(1, { measuredBytes: 0, heapBytes: 0 });
    expect(admission.submit(calc({ ...untrusted, request: 4, revision: 4 })).ok).toBe(true);
  });

  test('joining a running run also needs a fresh sample under the soft limit', () => {
    const { admission } = setup();
    const first = admitted(admission, calc(untrusted));
    admission.dispatch();
    admission.observeMemory(1, { measuredBytes: 800 * MIB, heapBytes: 0 });
    expect(admission.submit(calc({ ...untrusted, request: 2 }))).toMatchObject({
      reason: 'memory-soft-limit',
    });
    admission.observeMemory(1, { measuredBytes: 0, heapBytes: 0 });
    expect(admitted(admission, calc({ ...untrusted, request: 3 }))).toMatchObject({
      outcome: 'coalesced',
      job: first.job,
    });
  });

  test('a draining worker refuses resident growth and reader pins, not publication', () => {
    const { admission } = setup();
    admission.reserveResident(1, 1, 64 * MIB, 'untrusted');
    admission.drainWorker(1);
    expect(admission.reserveResident(1, 1, 65 * MIB, 'untrusted')).toMatchObject({
      reason: 'worker-draining',
    });
    expect(admission.reserveResident(1, 1, 32 * MIB, 'untrusted')).toEqual({ ok: true });
    const layer = { session: 1, revision: 1, generation: 1 };
    expect(admission.pin(1, layer, 'reader')).toMatchObject({ reason: 'worker-draining' });
    expect(admission.pin(1, layer, 'publication').ok).toBe(true);
  });

  test('pin holds and resident sessions on one worker are bounded', () => {
    const { admission } = setup();
    let pins = 0;
    let residents = 0;
    for (let i = 1; i <= 128; i += 1) {
      if (admission.pin(1, { session: 1, revision: 1, generation: 1 }, 'reader').ok) pins += 1;
      if (admission.reserveResident(1, i, 1, 'untrusted').ok) residents += 1;
    }
    expect([pins, residents]).toEqual([8, 2]);
  });
});

describe('attempt identity and stopped runs', () => {
  test('a late completion of attempt 1 cannot end attempt 2', () => {
    const { admission } = setup();
    const first = admitted(admission, calc());
    admission.dispatch();
    admission.finish(first.job, 1, { outcome: 'failed', cpuMicros: 0 });
    const retry = admitted(admission, calc());
    admission.dispatch();
    expect(admission.finish(first.job, 1, { outcome: 'completed', cpuMicros: 0 })).toEqual({
      known: false,
      effects: [],
    });
    expect(admission.lastConfirmed(retry.job)?.state).toBe('running');
    expect(
      ofKind(
        admission.finish(retry.job, 1, { outcome: 'completed', cpuMicros: 0 }).effects,
        'ended'
      )
    ).toMatchObject([{ job: retry.job, cause: 'completed' }]);
  });

  for (const stop of ['superseded', 'cpu', 'elapsed', 'elapsed-no-tick', 'termination'] as const) {
    test(`a ${stop} run that reports completed ends cancelled and keeps invalidations`, () => {
      const { clock, admission } = setup();
      const first = admitted(admission, calc());
      admission.dispatch();
      if (stop === 'superseded') admission.submit(calc({ request: 2, revision: 2 }));
      if (stop === 'cpu')
        admission.progress(first.job, 1, { phase: 'calculating', cpuMicros: 30_000_000 });
      if (stop === 'elapsed') {
        clock.advance(60_000);
        admission.tick();
      }
      if (stop === 'elapsed-no-tick') clock.advance(60_001);
      if (stop === 'termination') {
        admission.cancel(first.job);
        clock.advance(251);
        admission.tick();
      }
      expect(
        ofKind(
          admission.finish(first.job, 1, { outcome: 'completed', cpuMicros: 0 }).effects,
          'ended'
        )
      ).toMatchObject([{ cause: 'cancelled', invalidationsRetained: true }]);
    });
  }

  test('control: a run that was not stopped ends completed', () => {
    const { admission } = setup();
    const first = admitted(admission, calc());
    admission.dispatch();
    expect(
      ofKind(
        admission.finish(first.job, 1, { outcome: 'completed', cpuMicros: 0 }).effects,
        'ended'
      )
    ).toMatchObject([{ cause: 'completed', invalidationsRetained: false }]);
  });

  test('phases only move forward', () => {
    const { admission } = setup();
    const first = admitted(admission, calc());
    admission.dispatch();
    admission.progress(first.job, 1, { phase: 'publishing', cpuMicros: 800 });
    admission.progress(first.job, 1, { phase: 'validating', cpuMicros: 10 });
    expect(admission.lastConfirmed(first.job)?.phase).toBe('publishing');
  });

  test('CPU sums saturate at a safe integer', () => {
    const { admission } = setup();
    const first = admitted(admission, calc());
    admission.dispatch();
    admission.progress(first.job, 1, { phase: 'calculating', cpuMicros: 100 });
    admission.finish(first.job, 1, { outcome: 'failed', cpuMicros: 0 });
    const second = admitted(admission, calc());
    admission.dispatch();
    admission.progress(second.job, 1, { phase: 'calculating', cpuMicros: Number.MAX_SAFE_INTEGER });
    admission.finish(second.job, 1, { outcome: 'cancelled', cpuMicros: 0 });
    expect(Number.isSafeInteger(admission.records().at(-1)?.cpuJobMicros)).toBe(true);
  });
});

describe('request identity', () => {
  test('a live request with different content is a reuse, not a duplicate', () => {
    const { admission } = setup();
    admitted(admission, edit());
    expect(admission.submit(edit({ revision: 2 }))).toMatchObject({ reason: 'request-reused' });
    expect(admission.submit(edit({ bodyBytes: 2048 }))).toMatchObject({ reason: 'request-reused' });
    expect(admitted(admission, edit()).outcome).toBe('duplicate');
  });

  test('the content is part of the identity: live, after a failure and after a cancel', () => {
    const { admission } = setup();
    const first = admitted(admission, edit({ content: 'a' }));
    expect(admission.submit(edit({ content: 'b' }))).toMatchObject({ reason: 'request-reused' });
    expect(admission.submit(edit())).toMatchObject({ reason: 'request-reused' });
    expect(admitted(admission, edit({ content: 'a' })).outcome).toBe('duplicate');
    admission.dispatch();
    admission.finish(first.job, 1, { outcome: 'failed', cpuMicros: 0 });
    expect(admission.submit(edit({ content: 'b' }))).toMatchObject({ reason: 'request-reused' });
    const retry = admitted(admission, edit({ content: 'a' }));
    expect(retry.outcome).toBe('queued');
    admission.cancel(retry.job);
    expect(admission.submit(edit({ content: 'b' }))).toMatchObject({ reason: 'request-reused' });
    expect(admitted(admission, edit({ content: 'a' })).outcome).toBe('queued');
    // The ledger keeps the content for each identity: it has a bound.
    const long = 'x'.repeat(MAX_CONTENT_CHARS + 1);
    expect(admission.submit(edit({ request: 9, content: long }))).toMatchObject({
      reason: 'invalid-request',
    });
  });

  test('a merged request keeps its identity, is counted once and completes with its run', () => {
    const { admission } = setup();
    const first = admitted(admission, calc());
    admitted(admission, calc({ request: 2, revision: 2 }));
    expect(admitted(admission, calc({ request: 2, revision: 2 })).outcome).toBe('duplicate');
    expect(admission.submit(edit({ request: 2, revision: 2 }))).toMatchObject({
      reason: 'request-reused',
    });
    const [start] = admission.dispatch();
    expect(start).toMatchObject({ kind: 'start', requests: [1, 2], revision: 2 });
    expect(
      ofKind(
        admission.finish(first.job, 1, { outcome: 'completed', cpuMicros: 0 }).effects,
        'ended'
      )
    ).toMatchObject([{ requests: [1, 2], cause: 'completed' }]);
    expect(admission.records().at(-1)?.contributors).toBe(2);
    for (const request of [1, 2]) {
      expect(admission.submit(calc({ request, revision: request }))).toMatchObject({
        reason: 'duplicate-request',
      });
    }
  });

  test('a request older than the newest calculation is stale', () => {
    const { admission } = setup();
    admitted(admission, calc());
    admission.dispatch();
    admitted(admission, calc({ request: 2, revision: 2 }));
    expect(admission.submit(calc({ request: 3, revision: 1 }))).toMatchObject({
      reason: 'stale-revision',
    });
  });

  test('contributors to one run are bounded', () => {
    const { admission } = setup({ contributorsPerJob: 2, requestLinks: 12 });
    admitted(admission, calc());
    admitted(admission, calc({ request: 2 }));
    expect(admission.submit(calc({ request: 3 }))).toMatchObject({ reason: 'contributors' });
  });

  test('an expired run takes no new request; the new request queues by itself', () => {
    const { clock, admission } = setup();
    admitted(admission, calc());
    clock.advance(10_001);
    expect(admitted(admission, calc({ request: 2, revision: 2 })).outcome).toBe('queued');
    const effects = admission.dispatch();
    expect(ofKind(effects, 'ended')).toMatchObject([{ requests: [1], cause: 'expired' }]);
    expect(ofKind(effects, 'start')).toMatchObject([{ requests: [2] }]);
  });
});

describe('input budgets and quarantine', () => {
  test('a new request identity for a spent input is refused', () => {
    const { admission } = setup();
    const first = admitted(admission, calc());
    admission.dispatch();
    admission.progress(first.job, 1, { phase: 'calculating', cpuMicros: 30_000_000 });
    admission.finish(first.job, 1, { outcome: 'cancelled', cpuMicros: 0 });
    expect(admission.submit(calc({ request: 2 }))).toMatchObject({ reason: 'cpu-budget' });
    expect(admission.submit(calc())).toMatchObject({ reason: 'cpu-budget' });
    // Control: the next revision has its own budget.
    expect(admission.submit(calc({ request: 3, revision: 2 })).ok).toBe(true);
  });

  test('evicting request identities never restores a budget', () => {
    const { admission } = setup({ requestLinks: 40 });
    const first = admitted(admission, calc());
    admission.dispatch();
    admission.progress(first.job, 1, { phase: 'calculating', cpuMicros: 30_000_000 });
    admission.finish(first.job, 1, { outcome: 'cancelled', cpuMicros: 0 });
    for (let request = 2; request <= 60; request += 1) {
      const job = admitted(admission, edit({ request, revision: 100 + request })).job;
      admission.dispatch();
      admission.finish(job, 1, { outcome: 'completed', cpuMicros: 0 });
    }
    const again = admission.submit(calc());
    expect(again.ok).toBe(false);
    expect(admission.submit(calc({ request: 61 }))).toMatchObject({ reason: 'cpu-budget' });
    expect(admission.sizes().links).toBeLessThanOrEqual(40);
  });

  test('a CPU limit loss uses the whole budget; a lost worker charges its wall time', () => {
    const { clock, admission } = setup({}, { workers: 2 });
    admitted(admission, calc(untrusted));
    admission.dispatch();
    admission.workerLost(1, 'cpu');
    expect(admission.submit(calc({ ...untrusted, worker: 2 }))).toMatchObject({
      reason: 'cpu-budget',
    });
    const other = admitted(admission, calc({ session: 2, workbook: 2, worker: 2 }));
    admission.dispatch();
    clock.advance(2_000);
    admission.workerLost(2, 'none');
    expect(admission.records().at(-1)).toMatchObject({ cause: 'lost', cpuJobMicros: 2_000_000 });
    expect(other.job).toBeGreaterThan(0);
  });

  test('a quarantined revision ends its queued edits instead of starting them', () => {
    const { admission } = setup();
    for (let request = 1; request <= 5; request += 1) admitted(admission, edit({ request }));
    for (let i = 0; i < 2; i += 1) {
      const [start] = ofKind(admission.dispatch(), 'start');
      admission.finish(start?.job ?? 0, 1, { outcome: 'failed', cpuMicros: 0 });
    }
    const effects = admission.dispatch();
    expect(ofKind(effects, 'start')).toEqual([]);
    expect(ofKind(effects, 'ended').map((e) => e.cause)).toEqual([
      'quarantined',
      'quarantined',
      'quarantined',
    ]);
    expect(admission.submit(edit({ request: 6 }))).toMatchObject({ reason: 'quarantined' });
  });
});

describe('scoping, rates and bounds', () => {
  test('ledgers belong to a tenant and workbook; a session cannot change owner', () => {
    const { admission } = setup();
    for (const request of [1, 2]) {
      const job = admitted(admission, calc({ session: 11, request })).job;
      admission.dispatch();
      admission.finish(job, 1, { outcome: 'failed', cpuMicros: 0 });
    }
    expect(admission.submit(calc({ session: 11, request: 3 }))).toMatchObject({
      reason: 'quarantined',
    });
    expect(admission.submit(calc({ tenant: 2, session: 22, request: 3 })).ok).toBe(true);
    expect(admission.submit(calc({ tenant: 2, session: 11, request: 9 }))).toMatchObject({
      reason: 'invalid-request',
    });
  });

  test('one session at a time has live work for a workbook', () => {
    const { admission } = setup({}, { workers: 2 });
    admitted(admission, calc());
    admission.dispatch();
    expect(admission.submit(calc({ session: 2, worker: 2 }))).toMatchObject({
      reason: 'workbook-pending',
    });
    expect(admission.submit(calc({ session: 2, workbook: 2, worker: 2 })).ok).toBe(true);
  });

  test('progress updates are rate limited per session, across its jobs', () => {
    const { admission } = setup();
    let forwards = 0;
    for (let request = 1; request <= 8; request += 1) {
      const job = admitted(admission, edit({ request, revision: request })).job;
      admission.dispatch();
      for (let i = 0; i < 5; i += 1) {
        const report = admission.progress(job, 1, { phase: 'staging', cpuMicros: 0 });
        if (report.known && report.forward) forwards += 1;
      }
      admission.finish(job, 1, { outcome: 'completed', cpuMicros: 0 });
    }
    expect(forwards).toBe(4);
  });

  test('an older session generation is refused after its record was replaced', () => {
    const { admission } = setup({ sessionsPerWorkbook: 1 });
    const job = admitted(admission, edit({ session: 5 })).job;
    admission.dispatch();
    admission.finish(job, 1, { outcome: 'completed', cpuMicros: 0 });
    const next = admitted(admission, edit({ session: 6, request: 1, revision: 2 })).job;
    admission.dispatch();
    admission.finish(next, 1, { outcome: 'completed', cpuMicros: 0 });
    expect(admission.submit(edit({ session: 5, request: 2, revision: 3 }))).toMatchObject({
      reason: 'request-expired',
    });
  });

  test('ledgers are bounded; a ledger with charges is never dropped', () => {
    const { clock, admission } = setup({ workbookLedgers: 2, ledgersPerTenant: 2 });
    for (const workbook of [1, 2]) {
      const job = admitted(admission, calc({ workbook, session: workbook })).job;
      admission.dispatch();
      admission.finish(job, 1, { outcome: 'failed', cpuMicros: 0 });
    }
    expect(admission.submit(calc({ workbook: 3, session: 3 }))).toMatchObject({
      reason: 'ledger-full',
    });
    clock.advance(10_000_000);
    expect(admission.submit(calc({ workbook: 3, session: 3 }))).toMatchObject({
      reason: 'ledger-full',
    });
    // The original input keeps its failure, also after a long time.
    expect(admission.submit(calc({ workbook: 1, session: 1, request: 2 }))).toMatchObject({
      ok: true,
      attempt: 2,
    });
    expect(admission.sizes().ledgers).toBe(2);
  });

  test('a ledger without charges goes after the retention time', () => {
    const { clock, admission } = setup({ workbookLedgers: 2, ledgersPerTenant: 2 });
    for (const workbook of [1, 2]) {
      const job = admitted(admission, calc({ workbook, session: workbook })).job;
      admission.dispatch();
      admission.finish(job, 1, { outcome: 'completed', cpuMicros: 0 });
    }
    expect(admission.submit(calc({ workbook: 3, session: 3 }))).toMatchObject({
      reason: 'ledger-full',
    });
    clock.advance(600_000);
    expect(admission.submit(calc({ workbook: 3, session: 3 })).ok).toBe(true);
    expect(admission.sizes().ledgers).toBe(2);
  });

  test('one tenant cannot fill the ledger table', () => {
    const { admission } = setup({ workbookLedgers: 4, ledgersPerTenant: 2 });
    for (const workbook of [1, 2]) {
      const job = admitted(admission, calc({ workbook, session: workbook })).job;
      admission.dispatch();
      admission.finish(job, 1, { outcome: 'failed', cpuMicros: 0 });
    }
    expect(admission.submit(calc({ workbook: 3, session: 3 }))).toMatchObject({
      reason: 'ledger-full',
    });
    expect(admission.submit(calc({ tenant: 2, workbook: 3, session: 3 })).ok).toBe(true);
  });

  test('many sessions and workbooks leave every table within its bound', () => {
    const { admission } = setup({
      workbookLedgers: 4,
      ledgersPerTenant: 4,
      sessionsPerWorkbook: 2,
    });
    for (let i = 1; i <= 200; i += 1) {
      const workbook = (i % 4) + 1;
      const result = admission.submit(edit({ workbook, session: i, request: 1, revision: i }));
      if (!result.ok) continue;
      admission.dispatch();
      admission.finish(result.job, 1, { outcome: 'completed', cpuMicros: 0 });
    }
    const sizes = admission.sizes();
    expect(sizes.ledgers).toBeLessThanOrEqual(4);
    expect(sizes.sessions).toBeLessThanOrEqual(8);
    expect(sizes.owners).toBeLessThanOrEqual(8);
    expect(sizes.lanes).toBe(0);
    expect(sizes.jobs).toBe(0);
  });
});

describe('callbacks, outcomes and scope', () => {
  test('a report from another worker does not reach the attempt', () => {
    const { admission } = setup({}, { workers: 2 });
    const first = admitted(admission, calc());
    admission.dispatch();
    expect(admission.progress(first.job, 2, { phase: 'publishing', cpuMicros: 1 })).toEqual({
      known: false,
    });
    expect(admission.finish(first.job, 2, { outcome: 'completed', cpuMicros: 0 })).toEqual({
      known: false,
      effects: [],
    });
    expect(admission.finish(first.job, 1, { outcome: 'completed', cpuMicros: 0 }).known).toBe(true);
  });

  test('a final CPU reading over the budget cancels a calculation that reports success', () => {
    const { admission } = setup();
    const first = admitted(admission, calc());
    admission.dispatch();
    const ended = admission.finish(first.job, 1, { outcome: 'completed', cpuMicros: 30_000_001 });
    expect(ofKind(ended.effects, 'ended')).toMatchObject([
      { cause: 'cancelled', invalidationsRetained: true },
    ]);
    expect(admission.records().at(-1)).toMatchObject({ cancelReason: 'cpu-budget' });
    expect(admission.submit(calc({ request: 2 }))).toMatchObject({ reason: 'cpu-budget' });
  });

  test('a stopped edit that reports completed stays completed, because it can be durable', () => {
    const { clock, admission } = setup();
    const job = admitted(admission, edit()).job;
    admission.dispatch();
    clock.advance(60_001);
    const ended = admission.finish(job, 1, { outcome: 'completed', cpuMicros: 0 });
    expect(ofKind(ended.effects, 'ended')).toMatchObject([{ cause: 'completed' }]);
    expect(admission.records().at(-1)).toMatchObject({ cancelReason: 'elapsed-budget' });
  });

  test('refused user edits are not worker faults and never block a correcting edit', () => {
    const { admission } = setup();
    for (const request of [1, 2, 3]) {
      const job = admitted(admission, edit({ request })).job;
      admission.dispatch();
      admission.finish(job, 1, { outcome: 'refused', cpuMicros: 10 });
    }
    const fixed = admitted(admission, edit({ request: 4 }));
    expect(fixed.attempt).toBe(1);
    expect(ofKind(admission.dispatch(), 'start')).toMatchObject([{ job: fixed.job }]);
    // Control: worker faults at the same base do quarantine it.
    admission.finish(fixed.job, 1, { outcome: 'failed', cpuMicros: 0 });
    const again = admitted(admission, edit({ request: 5 })).job;
    admission.dispatch();
    admission.finish(again, 1, { outcome: 'failed', cpuMicros: 0 });
    expect(admission.submit(edit({ request: 6 }))).toMatchObject({ reason: 'quarantined' });
  });

  test('only requests with the same scope join one run', () => {
    const { admission } = setup();
    admitted(admission, calc());
    expect(admission.submit(calc({ request: 2, scope: 2 }))).toMatchObject({
      reason: 'scope-conflict',
    });
    expect(admission.submit(calc({ scope: 2 }))).toMatchObject({ reason: 'request-reused' });
    expect(admitted(admission, calc({ request: 3 })).outcome).toBe('coalesced');
  });

  test('a queued start waits while current memory is over the limit, then starts', () => {
    const { clock, admission } = setup();
    const job = admitted(admission, calc({ ...untrusted, memoryBytes: 100 * MIB })).job;
    admission.observeMemory(1, { measuredBytes: 700 * MIB, heapBytes: 0 });
    expect(admission.dispatch()).toEqual([]);
    expect(admission.counters().events.startsDeferred).toBe(1);
    clock.advance(1_000);
    admission.observeMemory(1, { measuredBytes: 100 * MIB, heapBytes: 0 });
    expect(ofKind(admission.dispatch(), 'start')).toMatchObject([{ job }]);
  });

  test('a deferred start expires if the pressure stays', () => {
    const { clock, admission } = setup();
    admitted(admission, calc({ ...untrusted, memoryBytes: 100 * MIB }));
    admission.observeMemory(1, { measuredBytes: 700 * MIB, heapBytes: 0 });
    admission.dispatch();
    clock.advance(10_000);
    admission.observeMemory(1, { measuredBytes: 700 * MIB, heapBytes: 0 });
    expect(ofKind(admission.dispatch(), 'ended')).toMatchObject([
      { cause: 'expired', invalidationsRetained: true },
    ]);
  });
});

describe('read-only edits', () => {
  test('a read that succeeds after a stop request ends cancelled, so its exact retry runs', () => {
    for (const readOnly of [true, false]) {
      const { admission } = setup();
      const req = edit({ request: 7, readOnly, bodyBytes: 52, content: 'aa' });
      const { job } = admitted(admission, req);
      admission.dispatch();
      admission.cancel(job);
      const done = admission.finish(job, 1, { outcome: 'completed', cpuMicros: 0 });
      expect(ofKind(done.effects, 'ended')[0]?.cause).toBe(readOnly ? 'cancelled' : 'completed');
      expect(admission.submit(req)).toMatchObject(
        readOnly ? { ok: true, outcome: 'queued' } : { reason: 'duplicate-request' }
      );
    }
  });

  test('a read-only flag that is not a boolean refuses the request', () => {
    const bad = { ...edit(), readOnly: 1 } as unknown as AdmissionRequest;
    expect(setup().admission.submit(bad)).toMatchObject({ reason: 'invalid-request' });
  });
});

describe('operations that never began', () => {
  test('withdraw their attempt, so the same input runs again', () => {
    for (const notStarted of [true, false]) {
      const { admission } = setup();
      const answers: string[] = [];
      for (let request = 1; request <= 4; request++) {
        const sent = admission.submit(
          edit({ request, readOnly: true, bodyBytes: 52, content: 'ab' })
        );
        if (!sent.ok) {
          answers.push(sent.reason);
          continue;
        }
        admission.dispatch();
        admission.finish(sent.job, 1, { outcome: 'cancelled', cpuMicros: 0, notStarted });
        answers.push(admission.records().at(-1)?.cancelReason ?? 'none');
      }
      expect(answers).toEqual(
        notStarted ? ['client', 'client', 'client', 'client'] : ['none', 'none', 'none', 'attempts']
      );
    }
  });

  test('keep an elapsed budget or an earlier cancel reason', () => {
    const { clock, admission } = setup();
    const late = admitted(admission, calc({ request: 1 })).job;
    admission.dispatch();
    clock.advance(60_000);
    admission.finish(late, 1, { outcome: 'cancelled', cpuMicros: 0, notStarted: true });
    expect(admission.records().at(-1)?.cancelReason).toBe('elapsed-budget');
    const preempted = admitted(admission, calc({ request: 2, session: 2, workbook: 2 })).job;
    admission.dispatch();
    admission.cancel(preempted, 'preempted');
    admission.finish(preempted, 1, { outcome: 'cancelled', cpuMicros: 0, notStarted: true });
    expect(admission.records().at(-1)?.cancelReason).toBe('preempted');
  });
});
