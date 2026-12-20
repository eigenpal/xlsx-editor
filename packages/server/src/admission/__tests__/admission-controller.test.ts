/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Admission controller (server-workbook-calculation task 1.3, design section 6; work check
// `worker.loss`). Synthetic metadata, a manual clock and typed effects only: no worker, no body,
// no storage. Each behavior has a negative control.
import { describe, expect, test } from 'bun:test';
import type { AdmissionEffect, AdmissionRequest } from '../controller-types';
import { AdmissionController } from '../controller';
import { type AdmissionLimits, resolveAdmissionLimits } from '../limits';
import { MIB, ManualClock, PROVEN, calc, edit } from './admission-fixtures';

function setup(
  lower: Partial<Record<keyof AdmissionLimits, number>> = {},
  weightOf?: (tenant: number) => number
) {
  const resolved = resolveAdmissionLimits(lower);
  if (!resolved.ok) throw new Error(resolved.reason);
  const clock = new ManualClock();
  const admission = new AdmissionController({ clock, limits: resolved.limits, weightOf });
  expect(admission.registerWorker(1, PROVEN)).toEqual({
    ok: true,
    acceptsUntrusted: true,
    fault: undefined,
  });
  expect(admission.registerWorker(2, PROVEN).ok).toBe(true);
  return { clock, admission };
}

function admitted(admission: AdmissionController, request: AdmissionRequest) {
  const result = admission.submit(request);
  if (!result.ok) throw new Error(`refused: ${result.reason}`);
  return result;
}

const starts = (effects: readonly AdmissionEffect[]) =>
  effects.flatMap((e) => (e.kind === 'start' ? [e] : []));
const ofKind = <K extends AdmissionEffect['kind']>(effects: readonly AdmissionEffect[], kind: K) =>
  effects.filter((e): e is Extract<AdmissionEffect, { kind: K }> => e.kind === kind);

describe('isolation and request checks before any body read', () => {
  test('untrusted work needs proven isolation on its worker; there is no bypass', () => {
    const clock = new ManualClock();
    const admission = new AdmissionController({ clock });
    expect(admission.registerWorker(1, { kind: 'absent' })).toEqual({
      ok: true,
      acceptsUntrusted: false,
      fault: 'absent',
    });
    expect(admission.registerWorker(2, { ...PROVEN, swapMaxBytes: 4096 })).toMatchObject({
      acceptsUntrusted: false,
      fault: 'swap',
    });
    expect(admission.submit(calc({ trust: 'untrusted' }))).toEqual({
      ok: false,
      reason: 'isolation-unproven',
    });
    expect(admission.submit(calc({ trust: 'untrusted', worker: 2 }))).toMatchObject({
      reason: 'isolation-unproven',
    });
    expect(admission.reserveResident(1, 1, MIB, 'untrusted')).toMatchObject({
      reason: 'isolation-unproven',
    });
    // Control: trusted synthetic work runs without hard isolation, for local tests only.
    expect(admission.submit(calc({ trust: 'trusted-synthetic' })).ok).toBe(true);
    expect(admission.registerWorker(3, PROVEN)).toEqual({ ok: false, reason: 'worker-limit' });
    expect(admission.registerWorker(1, PROVEN)).toEqual({ ok: false, reason: 'duplicate-worker' });
  });

  test('untrusted work on a proven worker needs a fresh memory sample', () => {
    const { clock, admission } = setup();
    expect(admission.submit(calc({ trust: 'untrusted' }))).toMatchObject({
      reason: 'memory-unmeasured',
    });
    admission.observeMemory(1, { measuredBytes: 50 * MIB, heapBytes: 20 * MIB });
    expect(admission.submit(calc({ trust: 'untrusted' })).ok).toBe(true);
    clock.advance(5_001);
    expect(admission.submit(edit({ trust: 'untrusted', request: 2 }))).toMatchObject({
      reason: 'memory-unmeasured',
    });
  });

  test('oversized metadata and malformed fields are refused with nothing reserved', () => {
    const { admission } = setup();
    expect(admission.submit(calc({ metadataBytes: 64 * 1024 + 1 }))).toMatchObject({
      reason: 'metadata-too-large',
    });
    expect(admission.submit(calc({ metadataBytes: 64 * 1024 })).ok).toBe(true);
    for (const bad of [
      calc({ tenant: 0, request: 9 }),
      calc({ session: 1.5, request: 9 }),
      calc({ revision: Number.MAX_SAFE_INTEGER + 1, request: 9 }),
      { ...calc({ request: 9 }), bodyBytes: 1 },
      edit({ bodyBytes: 0, request: 9 }),
      edit({ bodyBytes: 2048, memoryBytes: 1024, request: 9 }),
      { ...calc({ request: 9 }), queue: 'other' as 'edit' },
    ]) {
      expect(admission.submit(bad)).toEqual({ ok: false, reason: 'invalid-request' });
    }
    expect(admission.submit(calc({ worker: 7, session: 5 }))).toMatchObject({
      reason: 'worker-unknown',
    });
    const snapshot = admission.counters();
    expect(snapshot.refusals['invalid-request']).toBe(7);
    expect(snapshot.refusals['metadata-too-large']).toBe(1);
    expect(snapshot.gauges.reservedBytes).toBe(MIB);
  });

  test('an invalid trusted weight refuses the request instead of guessing a weight', () => {
    const { admission } = setup({}, (tenant) => (tenant === 2 ? 9 : 1));
    expect(admission.submit(calc({ tenant: 2, session: 2, workbook: 2 }))).toMatchObject({
      reason: 'invalid-request',
    });
  });
});

describe('calculation queue', () => {
  test('one running and one pending run per session; newer requests coalesce and supersede', () => {
    const { admission } = setup();
    const first = admitted(admission, calc({ request: 10, revision: 1 }));
    const [start] = starts(admission.dispatch());
    expect(start).toMatchObject({ job: first.job, revision: 1, attempt: 1, worker: 1 });

    const second = admitted(admission, calc({ request: 11, revision: 2 }));
    expect(second.outcome).toBe('queued');
    expect(ofKind(second.effects, 'cancel')).toEqual([
      { kind: 'cancel', job: first.job, worker: 1, reason: 'superseded', ackDeadlineMs: 1_250 },
    ]);
    const third = admitted(admission, calc({ request: 12, revision: 3 }));
    expect(third).toMatchObject({ outcome: 'coalesced', job: second.job, effects: [] });
    const fourth = admitted(admission, calc({ request: 20, revision: 3 }));
    expect(fourth.outcome).toBe('coalesced');

    // The superseded run acknowledges; the pending run starts at the newest revision.
    expect(admission.dispatch()).toEqual([]);
    const done = admission.finish(first.job, 1, { outcome: 'cancelled', cpuMicros: 0 });
    expect(ofKind(done.effects, 'ended')[0]).toMatchObject({
      cause: 'cancelled',
      invalidationsRetained: true,
    });
    const [next] = starts(admission.dispatch());
    expect(next).toMatchObject({ job: second.job, revision: 3 });
    admission.finish(second.job, 1, { outcome: 'completed', cpuMicros: 0 });
    const records = admission.records();
    expect(records.at(-1)).toMatchObject({ contributors: 3, job: second.job });
    expect(records.at(-2)).toMatchObject({ cancelReason: 'superseded', contributors: 1 });
    expect(admission.counters().events.superseded).toBe(1);
  });

  test('a request at the running revision joins the running run; a same request is a duplicate', () => {
    const { admission } = setup();
    const first = admitted(admission, calc({ request: 1, revision: 4 }));
    admission.dispatch();
    expect(admitted(admission, calc({ request: 2, revision: 4 }))).toMatchObject({
      outcome: 'coalesced',
      job: first.job,
    });
    expect(admitted(admission, calc({ request: 1, revision: 4 }))).toMatchObject({
      outcome: 'duplicate',
      job: first.job,
    });
    expect(admission.submit(edit({ request: 1 }))).toMatchObject({ reason: 'request-reused' });
    admission.finish(first.job, 1, { outcome: 'completed', cpuMicros: 0 });
    expect(admission.records()[0]).toMatchObject({ contributors: 2 });
  });

  test('tenant, global, workbook and session bounds refuse before any reservation', () => {
    const { admission } = setup({
      calculationGlobal: 5,
      calculationPerTenant: 2,
      contributorsPerJob: 2,
      sessionLanes: 4,
    });
    admitted(admission, calc({ tenant: 1, session: 1, workbook: 1, request: 1 }));
    admitted(admission, calc({ tenant: 1, session: 2, workbook: 2, request: 1 }));
    expect(
      admission.submit(calc({ tenant: 1, session: 3, workbook: 3, request: 1 }))
    ).toMatchObject({ reason: 'calculation-tenant' });
    expect(
      admission.submit(calc({ tenant: 1, session: 3, workbook: 1, request: 1 }))
    ).toMatchObject({ reason: 'workbook-pending' });
    admitted(admission, calc({ tenant: 2, session: 3, workbook: 3, request: 1 }));
    admitted(admission, calc({ tenant: 3, session: 4, workbook: 4, worker: 2, request: 1 }));
    expect(
      admission.submit(calc({ tenant: 4, session: 5, workbook: 5, worker: 2, request: 1 }))
    ).toMatchObject({ reason: 'session-lanes' });
    admission.dispatch();
    admitted(
      admission,
      calc({ tenant: 3, session: 4, workbook: 4, worker: 2, request: 2, revision: 2 })
    );
    expect(
      admission.submit(calc({ tenant: 1, session: 1, workbook: 1, request: 2, revision: 2 }))
    ).toMatchObject({ reason: 'calculation-global' });
    expect(admission.counters().gauges.reservedBytes).toBe(5 * MIB);
  });

  test('a queued calculation expires after 10 s and keeps its invalidations', () => {
    const { clock, admission } = setup();
    admitted(admission, calc({ worker: 1, session: 1, request: 1 }));
    admission.dispatch();
    const waiting = admitted(admission, calc({ session: 1, request: 2, revision: 2 }));
    clock.advance(9_999);
    expect(ofKind(admission.tick(), 'ended')).toEqual([]);
    clock.advance(1);
    const ended = ofKind(admission.tick(), 'ended');
    expect(ended).toEqual([
      {
        kind: 'ended',
        job: waiting.job,
        queue: 'calculation',
        session: 1,
        requests: [2],
        cause: 'expired',
        invalidationsRetained: true,
      },
    ]);
    expect(admission.records().at(-1)).toMatchObject({
      queueWaitMs: 10_000,
      startedAtMs: undefined,
    });
  });
});

describe('edit queue and reserved edit capacity', () => {
  test('pauses intake before the batch limit, refuses at it and resumes after a drain', () => {
    const { admission } = setup();
    const intake: string[] = [];
    const jobs: number[] = [];
    for (let request = 1; request <= 8; request += 1) {
      const result = admitted(admission, edit({ request }));
      intake.push(result.intake);
      jobs.push(result.job);
    }
    expect(intake).toEqual(['open', 'open', 'open', 'open', 'open', 'paused', 'paused', 'paused']);
    expect(admission.submit(edit({ request: 9 }))).toMatchObject({ reason: 'edit-batches' });
    const [first] = starts(admission.dispatch());
    expect(first?.job).toBe(jobs[0]);
    expect(
      ofKind(
        admission.finish(jobs[0] ?? 0, 1, { outcome: 'completed', cpuMicros: 0 }).effects,
        'resume-intake'
      )
    ).toEqual([]);
    admission.dispatch();
    admission.finish(jobs[1] ?? 0, 1, { outcome: 'completed', cpuMicros: 0 });
    admission.dispatch();
    const resumed = admission.finish(jobs[2] ?? 0, 1, { outcome: 'completed', cpuMicros: 0 });
    expect(ofKind(resumed.effects, 'resume-intake')).toEqual([
      { kind: 'resume-intake', session: 1 },
    ]);
    expect(admission.counters().events).toMatchObject({ intakePaused: 1, intakeResumed: 1 });
  });

  test('refuses past 512 KiB of edit bodies for one session', () => {
    const { admission } = setup();
    admitted(admission, edit({ request: 1, bodyBytes: 400 * 1024, memoryBytes: 400 * 1024 }));
    expect(
      admission.submit(edit({ request: 2, bodyBytes: 112 * 1024 + 1, memoryBytes: MIB }))
    ).toMatchObject({
      reason: 'edit-bytes',
    });
    expect(
      admitted(admission, edit({ request: 3, bodyBytes: 112 * 1024, memoryBytes: MIB })).intake
    ).toBe('paused');
  });

  test('an edit runs beside a calculation and fits in memory that calculations cannot use', () => {
    const { admission } = setup();
    const room = 768 * MIB - 32 * MIB - 16 * MIB;
    const big = admitted(admission, calc({ request: 1, memoryBytes: room }));
    expect(admission.submit(calc({ session: 2, workbook: 2, request: 1 }))).toMatchObject({
      reason: 'memory-soft-limit',
    });
    const small = admitted(
      admission,
      edit({ session: 2, workbook: 2, request: 2, memoryBytes: MIB })
    );
    const started = starts(admission.dispatch());
    expect(started.map((s) => [s.job, s.queue])).toEqual([
      [small.job, 'edit'],
      [big.job, 'calculation'],
    ]);
  });
});

describe('tenant fairness', () => {
  test('weighted rotation shares one worker slot 2:1 and no tenant starves', () => {
    const { admission } = setup({}, (tenant) => (tenant === 1 ? 2 : 1));
    for (let request = 1; request <= 6; request += 1) {
      admitted(admission, edit({ tenant: 1, session: 1, workbook: 1, request }));
      admitted(admission, edit({ tenant: 2, session: 2, workbook: 2, request }));
    }
    const order: number[] = [];
    let effects = admission.dispatch();
    for (let step = 0; step < 9; step += 1) {
      const [start] = starts(effects);
      if (start === undefined) break;
      order.push(start.tenant);
      admission.finish(start.job, 1, { outcome: 'completed', cpuMicros: 0 });
      effects = admission.dispatch();
    }
    expect(order).toEqual([1, 2, 1, 1, 2, 1, 1, 2, 1]);
  });
});

describe('budgets, cancellation and termination', () => {
  test('elapsed deadline cancels, a missing acknowledgement terminates, loss keeps the phase', () => {
    const { clock, admission } = setup();
    const job = admitted(admission, calc({ request: 1 })).job;
    const [start] = starts(admission.dispatch());
    expect(start?.deadlineMs).toBe(61_000);
    admission.progress(job, 1, { phase: 'calculating', cpuMicros: 1_000 });
    clock.set(61_000);
    expect(ofKind(admission.tick(), 'cancel')).toMatchObject([{ reason: 'elapsed-budget' }]);
    clock.advance(249);
    expect(ofKind(admission.tick(), 'terminate')).toEqual([]);
    clock.advance(1);
    expect(ofKind(admission.tick(), 'terminate')).toEqual([
      { kind: 'terminate', worker: 1, reason: 'cancel-timeout' },
    ]);
    expect(admission.submit(calc({ request: 2, revision: 2 }))).toMatchObject({
      reason: 'worker-draining',
    });
    const lost = admission.workerLost(1, 'none');
    expect(ofKind(lost.effects, 'ended')).toMatchObject([{ cause: 'terminated' }]);
    expect(admission.records().at(-1)).toMatchObject({
      phase: 'calculating',
      attempt: 1,
      cause: 'terminated',
      cpuAttemptMicros: 1_000,
    });
    expect(admission.counters().gauges.reservedBytes).toBe(0);
  });

  test('CPU across the job budget cancels; progress updates are rate limited', () => {
    const { clock, admission } = setup();
    const job = admitted(admission, calc({ request: 1 })).job;
    admission.dispatch();
    const forwards: boolean[] = [];
    for (let i = 0; i < 6; i += 1) {
      const result = admission.progress(job, 1, { phase: 'calculating', cpuMicros: i * 1_000 });
      forwards.push(result.known && result.forward);
    }
    expect(forwards).toEqual([true, true, true, true, false, false]);
    clock.advance(250);
    const over = admission.progress(job, 1, { phase: 'calculating', cpuMicros: 30_000_000 });
    // The report that stops the run is not forwarded.
    expect(over).toMatchObject({ known: true, forward: false });
    if (!over.known) return;
    expect(ofKind(over.effects, 'cancel')).toMatchObject([{ reason: 'cpu-budget' }]);
    // A report that lowers CPU or names an unknown phase changes nothing.
    admission.progress(job, 1, { phase: 'bogus' as 'staging', cpuMicros: 5 });
    expect(admission.lastConfirmed(job)).toEqual({
      phase: 'calculating',
      attempt: 1,
      state: 'cancelling',
    });
    admission.finish(job, 1, { outcome: 'cancelled', cpuMicros: 0 });
    expect(admission.progress(job, 1, { phase: 'publishing', cpuMicros: 1 })).toEqual({
      known: false,
    });
    expect(admission.finish(job, 1, { outcome: 'completed', cpuMicros: 0 })).toEqual({
      known: false,
      effects: [],
    });
    expect(admission.counters().events.cpuDiscardedMicros).toBe(30_000_000);
  });

  test('a client cancel ends a queued job now and asks a running job to stop', () => {
    const { admission } = setup();
    const running = admitted(admission, calc({ request: 1 })).job;
    admission.dispatch();
    const queuedEdit = admitted(admission, edit({ request: 2 })).job;
    const queuedEdit2 = admitted(admission, edit({ request: 3 })).job;
    expect(ofKind(admission.cancel(queuedEdit2).effects, 'ended')).toMatchObject([
      { cause: 'cancelled', invalidationsRetained: false },
    ]);
    expect(ofKind(admission.cancel(running).effects, 'cancel')).toMatchObject([
      { reason: 'client' },
    ]);
    expect(admission.cancel(running).effects).toEqual([]);
    expect(admission.cancel(9_999)).toEqual({ known: false, effects: [] });
    expect(admission.lastConfirmed(queuedEdit)?.state).toBe('queued');
  });
});

describe('worker loss, retries and quarantine', () => {
  test('an elapsed limit between ticks names only the running attempt', () => {
    const { admission } = setup();
    const active = admitted(admission, edit({ request: 1 })).job;
    admission.dispatch();
    const queued = admitted(admission, edit({ request: 2 })).job;
    const lost = admission.workerLost(1, 'elapsed');
    expect(ofKind(lost.effects, 'ended').map((e) => [e.job, e.cause, e.cancelReason])).toEqual([
      [active, 'lost', 'elapsed-budget'],
      [queued, 'lost', undefined],
    ]);
  });

  test('a limit event names the cause; without one the job is lost; the other worker serves', () => {
    const { admission } = setup();
    const a = admitted(admission, calc({ request: 1 })).job;
    const queued = admitted(admission, edit({ request: 2 })).job;
    admission.dispatch();
    admission.finish(queued, 1, { outcome: 'completed', cpuMicros: 0 });
    const late = admitted(admission, edit({ request: 3 })).job;
    admission.pin(1, { session: 1, revision: 1, generation: 1 }, 'reader');
    const lost = admission.workerLost(1, 'memory');
    expect(ofKind(lost.effects, 'ended').map((e) => [e.job, e.cause])).toEqual([
      [a, 'memory-limit'],
      [late, 'lost'],
    ]);
    expect(admission.counters().gauges).toMatchObject({ reservedBytes: 0, pinnedLayers: 0 });
    expect(admission.workerLost(1, 'none')).toEqual({ known: false, effects: [] });
    const other = admitted(admission, edit({ session: 2, workbook: 2, worker: 2, request: 1 }));
    expect(starts(admission.dispatch()).map((s) => s.job)).toEqual([other.job]);
    // Control: without a limit event, a lost worker proves no cause.
    admission.workerLost(2, 'none');
    expect(admission.records().at(-1)?.cause).toBe('lost');
  });

  test('a loss preserves elapsed CPU fractions and dispatches whole microseconds only', () => {
    for (const ms of [125, 125.0625, 125.9375]) {
      const { clock, admission } = setup();
      admitted(admission, calc());
      admission.dispatch();
      clock.advance(ms);
      admission.workerLost(1, 'none');
      expect(admission.records()[0]?.cpuJobMicros).toBe(ms * 1_000);
      expect(admission.registerWorker(1, PROVEN).ok).toBe(true);
      admitted(admission, calc());
      expect(starts(admission.dispatch())).toMatchObject([
        { attempt: 2, cpuRemainingMicros: Math.floor(30_000_000 - ms * 1_000) },
      ]);
    }
  });

  test('a fraction of one CPU microsecond cannot start a retry', () => {
    const { clock, admission } = setup({ jobCpuMicros: 125_063 });
    admitted(admission, calc());
    admission.dispatch();
    clock.advance(125.0625);
    admission.workerLost(1, 'none');
    expect(admission.records()[0]?.cpuJobMicros).toBe(125_062.5);
    expect(admission.registerWorker(1, PROVEN).ok).toBe(true);
    expect(admission.submit(calc())).toMatchObject({ ok: false, reason: 'cpu-budget' });
  });

  test('a retry is a new attempt with its own ordinal and the same input budget', () => {
    const { clock, admission } = setup();
    const first = admitted(admission, calc({ request: 5, revision: 3 }));
    admission.dispatch();
    admission.progress(first.job, 1, { phase: 'calculating', cpuMicros: 4_000_000 });
    clock.advance(1_000);
    admission.finish(first.job, 1, { outcome: 'failed', cpuMicros: 0 });

    expect(admission.submit(calc({ request: 5, revision: 4 }))).toMatchObject({
      reason: 'request-reused',
    });
    const retry = admitted(admission, calc({ request: 5, revision: 3 }));
    expect(retry.job).not.toBe(first.job);
    expect(retry.attempt).toBe(2);
    const [start] = starts(admission.dispatch());
    expect(start).toMatchObject({
      attempt: 2,
      retryOf: first.job,
      requests: [5],
      cpuRemainingMicros: 26_000_000,
    });
    expect(start?.deadlineMs).toBe(clock.nowMs() + 59_000);
    // Late reports from attempt 1 cannot reach attempt 2.
    expect(admission.progress(first.job, 1, { phase: 'publishing', cpuMicros: 1 })).toEqual({
      known: false,
    });
    expect(admission.finish(first.job, 1, { outcome: 'completed', cpuMicros: 0 })).toEqual({
      known: false,
      effects: [],
    });
    expect(admission.lastConfirmed(retry.job)).toEqual({
      phase: 'queued',
      attempt: 2,
      state: 'running',
    });
    admission.finish(retry.job, 1, { outcome: 'cancelled', cpuMicros: 0 });
    // A new request identity for the same input shares the attempts and the budget.
    const third = admitted(admission, calc({ request: 6, revision: 3 }));
    expect(third.attempt).toBe(3);
    admission.dispatch();
    admission.finish(third.job, 1, { outcome: 'cancelled', cpuMicros: 0 });
    expect(admission.submit(calc({ request: 7, revision: 3 }))).toMatchObject({
      reason: 'attempts',
    });
    expect(admission.records().at(-1)).toMatchObject({
      cpuJobMicros: 4_000_000,
      attempt: 3,
      retryOf: undefined,
    });
    expect(admission.records().at(-2)).toMatchObject({ retryOf: first.job, attempt: 2 });
  });

  test('a completed request is a duplicate, not a retry', () => {
    const { admission } = setup();
    const job = admitted(admission, edit({ request: 1 })).job;
    admission.dispatch();
    admission.finish(job, 1, { outcome: 'completed', cpuMicros: 0 });
    expect(admission.submit(edit({ request: 1 }))).toMatchObject({ reason: 'duplicate-request' });
  });

  test('retries are rate limited for each tenant', () => {
    const { clock, admission } = setup({ retryBurst: 1, attemptsPerJob: 3 });
    for (const request of [1, 2]) {
      const job = admitted(admission, edit({ request, revision: request })).job;
      admission.dispatch();
      admission.finish(job, 1, { outcome: 'cancelled', cpuMicros: 0 });
    }
    expect(admitted(admission, edit({ request: 1, revision: 1 })).attempt).toBe(2);
    expect(admission.submit(edit({ request: 2, revision: 2 }))).toMatchObject({
      reason: 'retry-rate',
    });
    clock.advance(1_000);
    expect(admitted(admission, edit({ request: 2, revision: 2 })).attempt).toBe(2);
  });

  test('two failures at one input revision quarantine it; a new revision is admitted', () => {
    const { admission } = setup();
    for (const request of [1, 2]) {
      const job = admitted(admission, calc({ request, revision: 9 })).job;
      admission.dispatch();
      admission.finish(job, 1, { outcome: 'failed', cpuMicros: 0 });
    }
    expect(admission.submit(calc({ request: 3, revision: 9 }))).toMatchObject({
      reason: 'quarantined',
    });
    expect(admission.submit(calc({ request: 4, revision: 10 })).ok).toBe(true);
    // Control: a client cancel is not a failure and never quarantines.
    const { admission: other } = setup();
    for (const request of [1, 2, 3]) {
      const job = admitted(other, calc({ request, revision: 9 })).job;
      other.dispatch();
      other.cancel(job);
      other.finish(job, 1, { outcome: 'cancelled', cpuMicros: 0 });
    }
    expect(other.submit(calc({ request: 4, revision: 9 })).ok).toBe(true);
    expect(admission.counters().events.quarantinedRevisions).toBe(1);
  });
});

describe('pins, release and diagnostics', () => {
  test('at most two pinned layers per worker; a slow reader is dropped, publication is kept', () => {
    const { admission } = setup();
    const layer = (generation: number) => ({ session: 1, revision: 1, generation });
    const reader = admission.pin(1, layer(1), 'reader');
    const publication = admission.pin(1, layer(2), 'publication');
    const third = admission.pin(1, layer(3), 'reader');
    expect(third).toMatchObject({ ok: true, dropped: reader.ok ? [reader.pin] : [] });
    expect(admission.pin(1, layer(4), 'save')).toMatchObject({ ok: true });
    expect(admission.pin(1, layer(5), 'reader')).toEqual({ ok: false, reason: 'pins' });
    expect(admission.retireWorker(1)).toEqual({ ok: false, reason: 'worker-busy' });
    if (publication.ok) admission.unpin(1, publication.pin);
    expect(admission.counters().events).toMatchObject({ pinsDropped: 2, pinRefused: 1 });
  });

  test('100 open and close cycles leave no job, lane, reservation or extra record', () => {
    const { clock, admission } = setup({ records: 16 });
    admission.reserveResident(1, 1, 100 * MIB, 'trusted-synthetic');
    for (let cycle = 1; cycle <= 100; cycle += 1) {
      const job = admitted(admission, calc({ request: cycle, revision: cycle })).job;
      const edited = admitted(admission, edit({ request: 1_000 + cycle, revision: cycle })).job;
      admission.dispatch();
      clock.advance(10);
      if (cycle % 3 === 0) admission.workerLost(1, 'none');
      else {
        admission.cancel(job);
        admission.finish(job, 1, { outcome: 'cancelled', cpuMicros: 0 });
        admission.finish(edited, 1, { outcome: 'completed', cpuMicros: 0 });
      }
      if (cycle % 3 === 0) admission.registerWorker(1, PROVEN);
    }
    const snapshot = admission.counters();
    expect(snapshot.gauges).toMatchObject({
      queuedCalculations: 0,
      queuedEdits: 0,
      runningCalculations: 0,
      runningEdits: 0,
    });
    expect(snapshot.gauges.reservedBytes).toBeLessThanOrEqual(100 * MIB);
    expect(admission.records()).toHaveLength(16);
    expect(admission.retireWorker(1).ok).toBe(true);
    expect(admission.retireWorker(2)).toEqual({ ok: true, releasedBytes: 0 });
  });

  test('counters and records carry no identifier or request value', () => {
    const { admission } = setup();
    const marker = 7_340_033;
    const job = admitted(
      admission,
      calc({
        tenant: marker,
        workbook: marker + 1,
        session: marker + 2,
        request: marker + 3,
        revision: marker + 4,
      })
    ).job;
    admission.dispatch();
    admission.finish(job, 1, { outcome: 'completed', cpuMicros: 0 });
    admission.submit(
      calc({ tenant: marker, session: marker + 5, workbook: marker + 6, metadataBytes: 1e9 })
    );
    const text = JSON.stringify({ counters: admission.counters(), records: admission.records() });
    for (let offset = 0; offset <= 6; offset += 1)
      expect(text).not.toContain(String(marker + offset));
    // Control: the same marker is visible when it is put into the serialized text.
    expect(`${text}${marker}`).toContain(String(marker));
  });

  test('a clock that goes back is counted and time does not go back', () => {
    const { clock, admission } = setup();
    admitted(admission, calc({ request: 1 }));
    clock.set(10);
    admission.dispatch();
    expect(admission.counters().events.clockRegressions).toBeGreaterThan(0);
    expect(admission.records()).toEqual([]);
    clock.set(11_000);
    expect(admission.tick()).toEqual([]);
  });
});

describe('the reason of a stop in the ended effect', () => {
  test('a final reading at a budget, a client cancel, and a control without a stop', () => {
    const limits = resolveAdmissionLimits({});
    if (!limits.ok) throw new Error(limits.reason);
    const { jobCpuMicros, jobElapsedMs } = limits.limits;
    const reasons: unknown[] = [];
    for (const step of ['cpu-at', 'elapsed-final', 'elapsed-at', 'client', 'below'] as const) {
      const { clock, admission } = setup();
      const job = admitted(admission, calc({ request: 1 })).job;
      admission.dispatch();
      if (step === 'elapsed-at') clock.advance(jobElapsedMs);
      if (step === 'client') admission.cancel(job);
      const cpuMicros = step === 'cpu-at' ? jobCpuMicros : 10;
      const ended = admission.finish(job, 1, {
        outcome: 'completed',
        cpuMicros,
        ...(step === 'elapsed-final' && { elapsedExhausted: true }),
      });
      if (!ended.known) throw new Error(step);
      const [end] = ofKind(ended.effects, 'ended');
      reasons.push([step, end?.cause, end?.cancelReason ?? 'none', 'cancelReason' in end!]);
    }
    expect(reasons).toEqual([
      ['cpu-at', 'cancelled', 'cpu-budget', true],
      ['elapsed-final', 'cancelled', 'elapsed-budget', true],
      ['elapsed-at', 'cancelled', 'elapsed-budget', true],
      ['client', 'cancelled', 'client', true],
      ['below', 'completed', 'none', false],
    ]);
  });
});
