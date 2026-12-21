/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Exclusive workers (server-workbook-calculation task 1.3, design section 6): one running job per
// worker for a supervisor with one operation slot. Synthetic metadata and a manual clock only.
// Each case has a control.
import { describe, expect, test } from 'bun:test';
import type { AdmissionEffect, AdmissionRequest } from '../controller-types';
import { AdmissionController } from '../controller';
import { type Job, type Lane, type WorkerState, preemptTargets } from '../job-state';
import { type AdmissionLimits, resolveAdmissionLimits } from '../limits';
import { MIB, ManualClock, PROVEN, calc, edit } from './admission-fixtures';

function setup(
  lower: Partial<Record<keyof AdmissionLimits, number>> = {},
  exclusive: boolean | 'omitted' = true
) {
  const resolved = resolveAdmissionLimits(lower);
  if (!resolved.ok) throw new Error(resolved.reason);
  const clock = new ManualClock();
  const options = { clock, limits: resolved.limits };
  const admission = new AdmissionController(
    exclusive === 'omitted' ? options : { ...options, exclusiveWorker: exclusive }
  );
  admission.registerWorker(1, PROVEN);
  admission.observeMemory(1, { measuredBytes: 0 });
  return { clock, admission };
}

function admitted(admission: AdmissionController, request: AdmissionRequest) {
  const result = admission.submit(request);
  if (!result.ok) throw new Error(`refused: ${result.reason}`);
  return result;
}

const ofKind = <K extends AdmissionEffect['kind']>(effects: readonly AdmissionEffect[], kind: K) =>
  effects.filter((e): e is Extract<AdmissionEffect, { kind: K }> => e.kind === kind);

const done = { outcome: 'completed' as const, cpuMicros: 10 };

describe('exclusive workers', () => {
  test('control: without the option, an edit and a calculation run together', () => {
    const { admission } = setup({}, 'omitted');
    admitted(admission, calc());
    admitted(admission, edit({ request: 2 }));
    expect(ofKind(admission.dispatch(), 'start').map((s) => s.queue)).toEqual([
      'edit',
      'calculation',
    ]);
  });

  test('starts one job at a time, edits first, in order', () => {
    const { admission } = setup();
    admitted(admission, edit({ request: 1, revision: 1 }));
    admitted(admission, edit({ request: 2, revision: 2 }));
    admitted(admission, calc({ request: 3, revision: 3 }));
    const order: string[] = [];
    for (let step = 0; step < 4; step += 1) {
      const starts = ofKind(admission.dispatch(), 'start');
      expect(starts.length).toBeLessThanOrEqual(1);
      const [start] = starts;
      if (start === undefined) break;
      order.push(start.queue);
      // A second dispatch while the job runs starts nothing and cancels nothing.
      expect(admission.dispatch()).toEqual([]);
      admission.finish(start.job, 1, done);
    }
    expect(order).toEqual(['edit', 'edit', 'calculation']);
    expect(admission.counters().cancels.preempted).toBe(0);
  });

  test('a ready edit preempts a running calculation exactly once, then starts after it ends', () => {
    const { admission } = setup();
    const run = admitted(admission, calc()).job;
    admission.dispatch();
    admission.progress(run, 1, { phase: 'calculating', cpuMicros: 2_000 });
    const change = admitted(admission, edit({ request: 2 })).job;
    const first = admission.dispatch();
    expect(ofKind(first, 'cancel')).toEqual([
      { kind: 'cancel', job: run, worker: 1, reason: 'preempted', ackDeadlineMs: 1_250 },
    ]);
    expect(ofKind(first, 'start')).toEqual([]);
    admitted(admission, edit({ request: 3, revision: 2 }));
    expect(admission.dispatch()).toEqual([]);
    const ended = admission.finish(run, 1, { outcome: 'completed', cpuMicros: 3_000 });
    expect(ofKind(ended.effects, 'ended')).toMatchObject([
      { cause: 'cancelled', invalidationsRetained: true },
    ]);
    expect(ofKind(admission.dispatch(), 'start')).toMatchObject([{ job: change, queue: 'edit' }]);
    expect(admission.counters().cancels.preempted).toBe(1);
    expect(admission.records().at(-1)).toMatchObject({ cpuAttemptMicros: 3_000 });
  });

  test('queue expiry applies until the real start', () => {
    const { clock, admission } = setup({ queueExpiryMs: 150 });
    const running = admitted(admission, edit()).job;
    admission.dispatch();
    admitted(admission, calc({ request: 2 }));
    clock.advance(200);
    admission.finish(running, 1, done);
    const effects = admission.dispatch();
    expect(ofKind(effects, 'start')).toEqual([]);
    expect(ofKind(effects, 'ended')).toMatchObject([{ cause: 'expired', queue: 'calculation' }]);
  });

  test('the memory check applies at the real start', () => {
    const { clock, admission } = setup();
    const running = admitted(admission, edit({ trust: 'untrusted' })).job;
    admission.dispatch();
    const waiting = admitted(
      admission,
      calc({ request: 2, trust: 'untrusted', memoryBytes: 100 * MIB })
    );
    admission.observeMemory(1, { measuredBytes: 700 * MIB });
    admission.finish(running, 1, done);
    expect(ofKind(admission.dispatch(), 'start')).toEqual([]);
    expect(admission.counters().events.startsDeferred).toBe(1);
    clock.advance(10);
    admission.observeMemory(1, { measuredBytes: 0 });
    expect(ofKind(admission.dispatch(), 'start')).toMatchObject([{ job: waiting.job }]);
  });

  test('the elapsed deadline includes the queue wait (see the elapsed tests)', () => {
    const { clock, admission } = setup({ jobElapsedMs: 500 });
    const running = admitted(admission, edit()).job;
    admission.dispatch();
    const waiting = admitted(admission, calc({ request: 2 })).job;
    clock.advance(100);
    admission.finish(running, 1, done);
    const [start] = ofKind(admission.dispatch(), 'start');
    expect(start).toMatchObject({ job: waiting, deadlineMs: clock.nowMs() + 400 });
  });

  test('a worker loss charges only the job that ran', () => {
    const { clock, admission } = setup();
    const running = admitted(admission, edit()).job;
    admission.dispatch();
    const waiting = admitted(admission, calc({ request: 2 })).job;
    clock.advance(1_000);
    const lost = admission.workerLost(1, 'none');
    expect(ofKind(lost.effects, 'ended').map((e) => [e.job, e.cause])).toEqual([
      [running, 'lost'],
      [waiting, 'lost'],
    ]);
    const records = admission.records();
    expect(records.find((r) => r.job === running)).toMatchObject({ cpuJobMicros: 1_000_000 });
    expect(records.find((r) => r.job === waiting)).toMatchObject({
      cpuJobMicros: 0,
      startedAtMs: undefined,
    });
    admission.registerWorker(1, PROVEN);
    admission.observeMemory(1, { measuredBytes: 0 });
    admitted(admission, calc({ request: 2 }));
    expect(ofKind(admission.dispatch(), 'start')).toMatchObject([
      { cpuRemainingMicros: 30_000_000 },
    ]);
  });

  test('a waiting job keeps its reservation, and repeated dispatch is stable', () => {
    const { admission } = setup();
    admitted(admission, edit({ memoryBytes: 2 * MIB }));
    admitted(admission, calc({ request: 2, memoryBytes: 3 * MIB }));
    expect(ofKind(admission.dispatch(), 'start')).toHaveLength(1);
    for (let i = 0; i < 3; i += 1) expect(admission.dispatch()).toEqual([]);
    expect(admission.counters().gauges).toMatchObject({
      reservedBytes: 5 * MIB,
      runningEdits: 1,
      queuedCalculations: 1,
    });
  });

  test('an edit on another worker does not preempt this worker', () => {
    const { admission } = setup();
    admission.registerWorker(2, PROVEN);
    admission.observeMemory(2, { measuredBytes: 0 });
    admitted(admission, calc());
    admission.dispatch();
    admitted(admission, edit({ session: 2, workbook: 2, worker: 2, request: 1 }));
    const effects = admission.dispatch();
    expect(ofKind(effects, 'cancel')).toEqual([]);
    expect(ofKind(effects, 'start')).toMatchObject([{ worker: 2, queue: 'edit' }]);
  });

  // Unit controls for the guards that the controller does not reach in exclusive mode: a worker
  // that terminates runs no `running` calculation, and a spent edit never waits at a lane head next
  // to a running calculation. The guards stay, so a later change cannot preempt work for nothing.
  describe('preemptTargets', () => {
    const job = (state: Job['state'], ordinal: number) => ({ state, ordinal }) as unknown as Job;
    const lane = (head: Job | undefined, worker = 1) =>
      ({ worker, edits: head === undefined ? [] : [head] }) as unknown as Lane;
    const host = (calc: Job | undefined, terminating = false) =>
      new Map([[1, { terminating, calcRunning: calc } as unknown as WorkerState]]);
    const all = () => true;

    test('control: a queued edit head selects the running calculation once', () => {
      const calcJob = job('running', 9);
      const lanes = [lane(job('queued', 1)), lane(job('queued', 2))];
      expect(preemptTargets(lanes, host(calcJob), all)).toEqual([calcJob]);
    });

    test('skips an ineligible edit, a calculation that is not running and a terminating worker', () => {
      const head = job('queued', 1);
      expect(preemptTargets([lane(head)], host(job('running', 9)), () => false)).toEqual([]);
      expect(preemptTargets([lane(head)], host(job('cancelling', 9)), all)).toEqual([]);
      expect(preemptTargets([lane(head)], host(job('running', 9), true), all)).toEqual([]);
      expect(preemptTargets([lane(job('running', 1))], host(job('running', 9)), all)).toEqual([]);
      expect(preemptTargets([lane(undefined)], host(job('running', 9)), all)).toEqual([]);
      expect(preemptTargets([lane(head, 2)], host(job('running', 9)), all)).toEqual([]);
    });
  });
});
