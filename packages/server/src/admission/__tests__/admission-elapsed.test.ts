/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The elapsed budget includes admitted queue wait (server-workbook-calculation task 1.3, design
// section 6). A job has one elapsed budget for its wait and its run, across retries at the same
// input, and a separate queue wait limit. Synthetic metadata and a manual clock only. Each case
// has a control.
import { describe, expect, test } from 'bun:test';
import type { AdmissionEffect, AdmissionRequest } from '../controller-types';
import { AdmissionController } from '../controller';
import { type AdmissionLimits, resolveAdmissionLimits } from '../limits';
import { closeInput, inputElapsedMs, openInput } from '../workbook-ledger';
import { ManualClock, PROVEN, calc, edit } from './admission-fixtures';

const SMALL = { jobElapsedMs: 500, queueExpiryMs: 150 };

function setup(
  lower: Partial<Record<keyof AdmissionLimits, number>> = SMALL,
  exclusiveWorker = true
) {
  const resolved = resolveAdmissionLimits(lower);
  if (!resolved.ok) throw new Error(resolved.reason);
  const clock = new ManualClock();
  const admission = new AdmissionController({ clock, limits: resolved.limits, exclusiveWorker });
  admission.registerWorker(1, PROVEN);
  admission.observeMemory(1, { measuredBytes: 0 });
  return { clock, admission };
}

function admitted(admission: AdmissionController, request: AdmissionRequest) {
  const result = admission.submit(request);
  if (!result.ok) throw new Error(`refused: ${result.reason}`);
  return result.job;
}

const ofKind = <K extends AdmissionEffect['kind']>(effects: readonly AdmissionEffect[], kind: K) =>
  effects.filter((e): e is Extract<AdmissionEffect, { kind: K }> => e.kind === kind);

const done = { outcome: 'completed' as const, cpuMicros: 10 };

/** Starts an edit that holds the exclusive worker, so the next job waits in admission. */
function holdWorker(admission: AdmissionController, request: number, revision = 1): number {
  const job = admitted(admission, edit({ request, revision }));
  expect(ofKind(admission.dispatch(), 'start')).toMatchObject([{ job }]);
  return job;
}

const recordOf = (admission: AdmissionController, job: number) =>
  admission.records().find((r) => r.job === job);

describe('elapsed budget with queue wait', () => {
  test('control: a job that does not wait gets the whole budget', () => {
    const { clock, admission } = setup();
    const job = admitted(admission, calc());
    expect(ofKind(admission.dispatch(), 'start')).toMatchObject([
      { job, deadlineMs: clock.nowMs() + 500 },
    ]);
  });

  test('after 100 ms of wait the executor gets 400 ms, and the wait measures stay separate', () => {
    const { clock, admission } = setup();
    const writer = holdWorker(admission, 1);
    const job = admitted(admission, calc({ request: 2 }));
    clock.advance(100);
    admission.finish(writer, 1, done);
    const [start] = ofKind(admission.dispatch(), 'start');
    expect(start).toMatchObject({ job, deadlineMs: clock.nowMs() + 400 });
    clock.advance(400);
    expect(ofKind(admission.tick(), 'cancel')).toMatchObject([{ job, reason: 'elapsed-budget' }]);
    admission.finish(job, 1, { outcome: 'cancelled', cpuMicros: 50 });
    expect(recordOf(admission, job)).toMatchObject({
      queueWaitMs: 100,
      runMs: 400,
      elapsedJobMs: 500,
      cpuJobMicros: 50,
    });
    expect(admission.counters().events.queueWaitMs).toBe(100);
  });

  test('a retry gets the budget less the wait and the run of earlier attempts', () => {
    const { clock, admission } = setup();
    const writer = holdWorker(admission, 1);
    const first = admitted(admission, calc({ request: 2 }));
    clock.advance(100);
    admission.finish(writer, 1, done);
    admission.dispatch();
    clock.advance(200);
    admission.finish(first, 1, { outcome: 'failed', cpuMicros: 40 });
    expect(recordOf(admission, first)).toMatchObject({
      queueWaitMs: 100,
      runMs: 200,
      elapsedJobMs: 300,
    });
    const writer2 = holdWorker(admission, 3, 2);
    const retry = admitted(admission, calc({ request: 4 }));
    clock.advance(50);
    admission.finish(writer2, 1, done);
    expect(ofKind(admission.dispatch(), 'start')).toMatchObject([
      { job: retry, attempt: 2, deadlineMs: clock.nowMs() + 150 },
    ]);
  });

  test('a queued job expires at the elapsed limit before the queue limit, with no CPU charge', () => {
    for (const wait of [99, 100]) {
      const { clock, admission } = setup();
      const first = admitted(admission, calc());
      admission.dispatch();
      clock.advance(400);
      admission.cancel(first, 'client');
      admission.finish(first, 1, { outcome: 'cancelled', cpuMicros: 70 });
      const writer = holdWorker(admission, 2);
      const retry = admitted(admission, calc({ request: 3 }));
      clock.advance(wait);
      const ticked = admission.tick();
      admission.finish(writer, 1, done);
      const later = admission.dispatch();
      if (wait === 99) {
        // Control: 1 ms is left, so the job starts with that much.
        expect(ofKind(ticked, 'ended')).toEqual([]);
        expect(ofKind(later, 'start')).toMatchObject([
          { job: retry, deadlineMs: clock.nowMs() + 1 },
        ]);
        continue;
      }
      expect(ofKind(ticked, 'ended')).toMatchObject([{ job: retry, cause: 'expired' }]);
      expect(later).toEqual([]);
      expect(recordOf(admission, retry)).toMatchObject({
        startedAtMs: undefined,
        cpuAttemptMicros: 0,
        cpuJobMicros: 70,
        elapsedJobMs: 500,
      });
    }
  });

  test('dispatch expires a job at the elapsed limit without a tick, and starts nothing stale', () => {
    const { clock, admission } = setup({ ...SMALL, queueExpiryMs: 500 });
    const writer = holdWorker(admission, 1);
    const job = admitted(admission, calc({ request: 2 }));
    clock.advance(500);
    // Only the calculation ends here. A deadline cancel of the writer belongs to `tick`.
    const effects = admission.dispatch();
    expect(effects.map((e) => e.kind)).toEqual(['ended']);
    expect(ofKind(effects, 'ended')).toMatchObject([{ job, cause: 'expired' }]);
    admission.finish(writer, 1, done);
    expect(admission.dispatch()).toEqual([]);
    expect(admission.tick()).toEqual([]);
  });

  test('the queue limit still applies on its own', () => {
    const { clock, admission } = setup({ jobElapsedMs: 60_000, queueExpiryMs: 150 });
    holdWorker(admission, 1);
    const job = admitted(admission, calc({ request: 2 }));
    clock.advance(149);
    expect(admission.tick()).toEqual([]);
    clock.advance(1);
    expect(ofKind(admission.tick(), 'ended')).toMatchObject([{ job, cause: 'expired' }]);
    expect(recordOf(admission, job)).toMatchObject({ queueWaitMs: 150, elapsedJobMs: 150 });
  });

  test('a request that joins the queued job does not extend its wait or its budget', () => {
    const { clock, admission } = setup();
    const writer = holdWorker(admission, 1);
    const job = admitted(admission, calc({ request: 2 }));
    clock.advance(80);
    const joined = admission.submit(calc({ request: 3, revision: 2 }));
    expect(joined).toMatchObject({ ok: true, outcome: 'coalesced', job });
    clock.advance(20);
    admission.finish(writer, 1, done);
    expect(ofKind(admission.dispatch(), 'start')).toMatchObject([
      { job, requests: [2, 3], deadlineMs: clock.nowMs() + 400 },
    ]);
  });

  test('a joined request expires with the queued job at the first admission time', () => {
    const { clock, admission } = setup();
    holdWorker(admission, 1);
    const job = admitted(admission, calc({ request: 2 }));
    clock.advance(100);
    admission.submit(calc({ request: 3, revision: 2 }));
    clock.advance(50);
    expect(ofKind(admission.tick(), 'ended')).toMatchObject([
      { job, requests: [2, 3], cause: 'expired' },
    ]);
  });

  test('preemption does not extend the budget of the resubmitted calculation', () => {
    const { clock, admission } = setup();
    const startMs = clock.nowMs();
    const first = admitted(admission, calc());
    admission.dispatch();
    clock.advance(200);
    const writer = admitted(admission, edit({ request: 2 }));
    expect(ofKind(admission.dispatch(), 'cancel')).toMatchObject([{ reason: 'preempted' }]);
    clock.advance(10);
    admission.finish(first, 1, { outcome: 'cancelled', cpuMicros: 30 });
    expect(recordOf(admission, first)).toMatchObject({ elapsedJobMs: 210 });
    expect(ofKind(admission.dispatch(), 'start')).toMatchObject([{ job: writer }]);
    const again = admitted(admission, calc({ request: 3 }));
    clock.advance(90);
    admission.finish(writer, 1, done);
    expect(ofKind(admission.dispatch(), 'start')).toMatchObject([
      { job: again, deadlineMs: startMs + 500, cpuRemainingMicros: 30_000_000 - 30 },
    ]);
  });

  test('a completion clears the elapsed charge', () => {
    const { clock, admission } = setup();
    const writer = holdWorker(admission, 1);
    const first = admitted(admission, calc({ request: 2 }));
    clock.advance(100);
    admission.finish(writer, 1, done);
    admission.dispatch();
    clock.advance(100);
    admission.finish(first, 1, done);
    expect(recordOf(admission, first)).toMatchObject({ elapsedJobMs: 200 });
    const next = admitted(admission, calc({ request: 3 }));
    expect(ofKind(admission.dispatch(), 'start')).toMatchObject([
      { job: next, deadlineMs: clock.nowMs() + 500 },
    ]);
  });

  test('a live run spends the budget before its interval closes', () => {
    const { clock, admission } = setup({ ...SMALL, queueExpiryMs: 500 }, false);
    const first = admitted(admission, edit({ request: 1 }));
    admission.dispatch();
    clock.advance(499);
    // Control: 1 ms is left, so the request is admitted and waits behind the run.
    const second = admission.submit(edit({ request: 2 }));
    expect(second).toMatchObject({ ok: true, outcome: 'queued' });
    admission.cancel(second.ok ? second.job : 0, 'client');
    clock.advance(1);
    expect(ofKind(admission.tick(), 'cancel')).toMatchObject([{ job: first }]);
    expect(admission.submit(edit({ request: 3 }))).toMatchObject({
      ok: false,
      reason: 'elapsed-budget',
    });
  });

  test('a queued job ends before dispatch when a run at its input spends the shared budget', () => {
    const { clock, admission } = setup({ ...SMALL, queueExpiryMs: 500 }, false);
    const first = admitted(admission, edit({ request: 1 }));
    admission.dispatch();
    clock.advance(490);
    const second = admitted(admission, edit({ request: 2 }));
    clock.advance(9);
    expect(admission.tick()).toEqual([]);
    clock.advance(1);
    const effects = admission.tick();
    expect(ofKind(effects, 'ended')).toMatchObject([{ job: second, cause: 'expired' }]);
    expect(ofKind(effects, 'cancel')).toMatchObject([{ job: first, reason: 'elapsed-budget' }]);
    admission.finish(first, 1, { outcome: 'cancelled', cpuMicros: 10 });
    expect(recordOf(admission, first)).toMatchObject({ elapsedJobMs: 500 });
    expect(admission.dispatch()).toEqual([]);
    expect(admission.submit(edit({ request: 3 }))).toMatchObject({
      ok: false,
      reason: 'elapsed-budget',
    });
  });

  test('a worker loss charges CPU only to the started job, and wait time to both', () => {
    const { clock, admission } = setup();
    const writer = holdWorker(admission, 1);
    const job = admitted(admission, calc({ request: 2 }));
    clock.advance(100);
    admission.workerLost(1, 'cpu');
    expect(recordOf(admission, writer)).toMatchObject({
      cause: 'cpu-limit',
      cpuJobMicros: 30_000_000,
    });
    expect(recordOf(admission, job)).toMatchObject({
      cause: 'lost',
      cpuJobMicros: 0,
      elapsedJobMs: 100,
    });
  });

  // Jobs at one input share its elapsed budget. Each interval in which a job of the input is live
  // is charged once, so two jobs that wait together pay for the wait once.
  describe('shared input, each interval once', () => {
    test('two edits at one input: the first is cancelled at 120 ms, the second gets 380 ms', () => {
      const { clock, admission } = setup({ ...SMALL, queueExpiryMs: 450 });
      const first = admitted(admission, edit({ request: 1 }));
      const second = admitted(admission, edit({ request: 2 }));
      expect(ofKind(admission.dispatch(), 'start')).toMatchObject([
        { job: first, deadlineMs: clock.nowMs() + 500 },
      ]);
      clock.advance(100);
      admission.cancel(first, 'client');
      clock.advance(20);
      admission.finish(first, 1, { outcome: 'cancelled', cpuMicros: 5 });
      expect(recordOf(admission, first)).toMatchObject({ elapsedJobMs: 120 });
      expect(ofKind(admission.dispatch(), 'start')).toMatchObject([
        { job: second, deadlineMs: clock.nowMs() + 380 },
      ]);
      clock.advance(380);
      expect(ofKind(admission.tick(), 'cancel')).toMatchObject([{ job: second }]);
      admission.finish(second, 1, { outcome: 'cancelled', cpuMicros: 5 });
      expect(recordOf(admission, second)).toMatchObject({ elapsedJobMs: 500, queueWaitMs: 120 });
    });

    test('a gap with no live job costs nothing, and earlier debits stay', () => {
      const { clock, admission } = setup();
      const first = admitted(admission, edit({ request: 1 }));
      admission.dispatch();
      clock.advance(100);
      admission.finish(first, 1, { outcome: 'failed', cpuMicros: 5 });
      clock.advance(1_000);
      const retry = admitted(admission, edit({ request: 2 }));
      clock.advance(30);
      expect(ofKind(admission.dispatch(), 'start')).toMatchObject([
        { job: retry, attempt: 2, deadlineMs: clock.nowMs() + 370 },
      ]);
    });

    test('a completion clears the shared charge, and each job keeps its own wait bound', () => {
      const { clock, admission } = setup({ ...SMALL, queueExpiryMs: 450 });
      const first = admitted(admission, edit({ request: 1 }));
      const second = admitted(admission, edit({ request: 2 }));
      const third = admitted(admission, edit({ request: 3 }));
      admission.dispatch();
      clock.advance(100);
      admission.finish(first, 1, done);
      // The input restarts at 0, but the second job waited 100 ms itself.
      expect(ofKind(admission.dispatch(), 'start')).toMatchObject([
        { job: second, deadlineMs: clock.nowMs() + 400 },
      ]);
      clock.advance(100);
      admission.finish(second, 1, { outcome: 'failed', cpuMicros: 5 });
      expect(recordOf(admission, second)).toMatchObject({ elapsedJobMs: 100 });
      // The input holds 100 ms since the completion. The third job waited 200 ms itself.
      expect(ofKind(admission.dispatch(), 'start')).toMatchObject([
        { job: third, deadlineMs: clock.nowMs() + 300 },
      ]);
    });

    test('a queued job that expires beside a run adds no time twice', () => {
      const { clock, admission } = setup({ ...SMALL, queueExpiryMs: 150 }, false);
      const first = admitted(admission, edit({ request: 1 }));
      const second = admitted(admission, edit({ request: 2 }));
      admission.dispatch();
      clock.advance(150);
      expect(ofKind(admission.tick(), 'ended')).toMatchObject([{ job: second, cause: 'expired' }]);
      expect(recordOf(admission, second)).toMatchObject({ elapsedJobMs: 150, cpuJobMicros: 0 });
      clock.advance(50);
      admission.finish(first, 1, { outcome: 'failed', cpuMicros: 5 });
      expect(recordOf(admission, first)).toMatchObject({ elapsedJobMs: 200 });
    });

    test('the input helpers count a live interval once, never go back and saturate', () => {
      const input = {
        queue: 'edit' as const,
        revision: 1,
        tag: '',
        cpuMicros: 0,
        elapsedMs: 0,
        chargedThroughMs: 0,
        provisionalMs: 0,
        attempts: 0,
        failures: 0,
        live: 0,
      };
      openInput(input, 100);
      openInput(input, 130);
      expect(inputElapsedMs(input, 160)).toBe(60);
      closeInput(input, 160);
      expect(inputElapsedMs(input, 190)).toBe(90);
      closeInput(input, 200);
      expect(input).toMatchObject({ elapsedMs: 100, live: 0 });
      // Control: with no live job, time adds nothing.
      expect(inputElapsedMs(input, 10_000)).toBe(100);
      openInput(input, 10_000);
      expect(inputElapsedMs(input, 9_000)).toBe(100);
      closeInput(input, 9_000);
      expect(input).toMatchObject({ elapsedMs: 100, chargedThroughMs: 10_000 });
      input.elapsedMs = Number.MAX_SAFE_INTEGER - 1;
      openInput(input, 10_000);
      expect(inputElapsedMs(input, 20_000)).toBe(Number.MAX_SAFE_INTEGER);
    });
  });
});
