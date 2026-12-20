import { describe, expect, test } from 'bun:test';

import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry.ts';
import { disclosureCount } from './declassify.ts';
import { projectCounters, projectSupervisor, residencySpec } from './projection.ts';
import { collect, type Collected } from './recorder.ts';
import { reconcile } from './reconcile.ts';
import { residencySink, supervisorSink } from './sinks.ts';
import { SECRET, testRecorder } from './test-support.ts';
import { residencyRun, supervisorCounters, supervisorTelemetry } from './test-owners.ts';

const MIB = 1024 * 1024;

/** Events in the order that the supervisor emits them for a few small runs. */
function lifecycle(): SupervisorEvent[] {
  return [
    { kind: 'worker-ready', atMs: 1, worker: 1 },
    {
      kind: 'refused',
      atMs: 2,
      reason: 'admission',
      admission: 'calculation-tenant',
      residency: 'none',
    },
    { kind: 'refused', atMs: 2, reason: 'work-limit', admission: 'none', residency: 'work-limit' },
    { kind: 'refused', atMs: 2, reason: 'not-resident', admission: 'none', residency: 'none' },
    // A calculation that a client cancels while it runs.
    {
      kind: 'operation-began',
      atMs: 3,
      worker: 1,
      op: 1,
      job: 1,
      command: 'compute',
      attempt: 1,
      waitMs: 0.5,
    },
    {
      kind: 'operation-ended',
      atMs: 9,
      worker: 1,
      op: 1,
      job: 1,
      command: 'compute',
      end: 'cancelled',
      cpuMicros: 700,
      elapsedMs: 6,
      replyBytes: 0,
      peakMemoryBytes: 8 * MIB,
    },
    { kind: 'job-ended', atMs: 9, job: 1, cause: 'cancelled', contributors: 1, shutdown: false },
    // A queued calculation that a client cancels: it never begins.
    { kind: 'job-ended', atMs: 10, job: 2, cause: 'cancelled', contributors: 1, shutdown: false },
    // An edit that completes, then a maintenance checkpoint with job 0.
    {
      kind: 'operation-began',
      atMs: 11,
      worker: 1,
      op: 2,
      job: 3,
      command: 'echo',
      attempt: 1,
      waitMs: 0,
    },
    {
      kind: 'operation-ended',
      atMs: 12,
      worker: 1,
      op: 2,
      job: 3,
      command: 'echo',
      end: 'completed',
      cpuMicros: 300,
      elapsedMs: 1,
      replyBytes: 40,
      peakMemoryBytes: null,
    },
    { kind: 'job-ended', atMs: 12, job: 3, cause: 'completed', contributors: 2, shutdown: false },
    {
      kind: 'operation-began',
      atMs: 13,
      worker: 1,
      op: 3,
      job: 0,
      command: 'checkpoint',
      attempt: 0,
      waitMs: 0,
    },
    {
      kind: 'operation-ended',
      atMs: 14,
      worker: 1,
      op: 3,
      job: 0,
      command: 'checkpoint',
      end: 'completed',
      cpuMicros: null,
      elapsedMs: null,
      replyBytes: 0,
      peakMemoryBytes: null,
    },
    // A second worker hits its memory limit. The job ends before the retirement that proves it.
    { kind: 'worker-ready', atMs: 15, worker: 2 },
    {
      kind: 'operation-began',
      atMs: 16,
      worker: 2,
      op: 4,
      job: 4,
      command: 'compute',
      attempt: 1,
      waitMs: 0,
    },
    {
      kind: 'operation-ended',
      atMs: 20,
      worker: 2,
      op: 4,
      job: 4,
      command: 'compute',
      end: 'worker-lost',
      cpuMicros: 900,
      elapsedMs: 4,
      replyBytes: 0,
      peakMemoryBytes: 1024 * MIB,
    },
    {
      kind: 'job-ended',
      atMs: 20,
      job: 4,
      cause: 'memory-limit',
      contributors: 1,
      shutdown: false,
    },
    {
      kind: 'worker-retired',
      atMs: 21,
      worker: 2,
      cause: 'lost',
      attribution: 'memory-limit',
      cleanup: 'verified',
      limit: 'memory',
      pidsEvents: 2,
      peakMemoryBytes: 1024 * MIB,
      cpuMicros: 900,
    },
    {
      kind: 'worker-retired',
      atMs: 30,
      worker: 1,
      cause: 'close',
      attribution: 'closed',
      cleanup: 'verified',
      limit: 'none',
      pidsEvents: 0,
      peakMemoryBytes: 9 * MIB,
      cpuMicros: 1_000,
    },
    { kind: 'reclaim-confirmed', atMs: 31, workers: 2 },
  ];
}

function traceOf(events: readonly unknown[]): {
  trace: Collected;
  stats: ReturnType<ReturnType<typeof supervisorSink>['stats']>;
} {
  const { recorder } = testRecorder();
  const s = supervisorSink<unknown>(recorder);
  for (const e of events) s.sink(e);
  return { trace: collect(recorder), stats: s.stats() };
}

describe('the supervisor sink over real event shapes', () => {
  test('a supervisor-only trace reconciles complete, with worker evidence unavailable', () => {
    const { trace, stats } = traceOf(lifecycle());
    expect(stats).toEqual({ events: 20, unreadable: 0, overflow: 0 });
    expect(trace.loss).toEqual({ events: 0, bytes: 0, refused: 0, unclocked: 0 });
    const r = reconcile(trace);
    expect(r.findings).toEqual([]);
    expect(r.totals.workerRecords).toBe(0);
    expect(
      r.jobs.map((j) => [
        j.end,
        j.provenExit,
        j.cpuUsefulMicros,
        j.cpuDiscardedMicros,
        j.workerEvidence,
      ])
    ).toEqual([
      ['cancelled', 'closed', 0, 700, 'unavailable'],
      ['cancelled', null, 0, 0, 'unavailable'],
      ['completed', 'closed', 300, 0, 'unavailable'],
      ['memory-limit', 'memory-limit', 0, 900, 'unavailable'],
    ]);
    // Three refusals, each written by the boundary that named the reason.
    expect(trace.events.filter((e) => e.kind === 'refuse').map((e) => [e.author, e.code])).toEqual([
      ['admission', 'calculation-tenant'],
      ['residency', 'work-limit'],
      ['supervisor', 'not-resident'],
    ]);
    // A pids observation is never written as a cause.
    expect(trace.events.filter((e) => e.kind === 'limit-event').map((e) => e.code)).toEqual([
      'memory',
    ]);
  });

  test('a memory-limit end with no outside limit reading is unproven', () => {
    const events = lifecycle().map((e) =>
      e.kind === 'worker-retired' && e.worker === 2
        ? { ...e, limit: 'none' as const, attribution: 'worker-lost' as const }
        : e
    );
    const r = reconcile(traceOf(events).trace);
    expect(r.findings.map((f) => f.code)).toEqual(['unproven-limit']);
    expect(r.jobs[3]!.provenExit).toBe('worker-lost');
  });

  test('an operation without its end, or an end without its begin, is a finding', () => {
    const all = lifecycle();
    const noEnd = all.filter((e) => !(e.kind === 'operation-ended' && e.op === 2));
    expect(reconcile(traceOf(noEnd).trace).findings.map((f) => f.code)).toContain(
      'operation-unpaired'
    );
    const noBegin = all.filter((e) => !(e.kind === 'operation-began' && e.op === 3));
    expect(reconcile(traceOf(noBegin).trace).findings.map((f) => f.code)).toContain(
      'operation-unpaired'
    );
  });

  test('past the open operation bound, a CPU reading is counted as overflow, never guessed', () => {
    const begins: SupervisorEvent[] = Array.from({ length: 65 }, (_, i) => ({
      kind: 'operation-began',
      atMs: 1,
      worker: 1,
      op: i + 1,
      job: i + 1,
      command: 'compute',
      attempt: 1,
      waitMs: 0,
    }));
    const last: SupervisorEvent = {
      kind: 'operation-ended',
      atMs: 2,
      worker: 1,
      op: 65,
      job: 65,
      command: 'compute',
      end: 'completed',
      cpuMicros: 5,
      elapsedMs: 1,
      replyBytes: 0,
      peakMemoryBytes: null,
    };
    const { trace, stats } = traceOf([...begins, last]);
    expect(stats.overflow).toBe(2);
    expect(trace.events.filter((e) => e.kind === 'cpu')).toEqual([]);
  });
});

describe('unreadable events', () => {
  test('a sink never throws, refuses each unreadable event and leaks nothing', () => {
    const hostile = new Proxy(
      {},
      {
        get() {
          throw new Error(SECRET.text);
        },
      }
    );
    const getter = Object.defineProperty({}, 'kind', {
      get() {
        throw new Error(SECRET.path);
      },
    });
    const events: unknown[] = [
      null,
      7,
      SECRET.text,
      hostile,
      getter,
      { kind: 'zq-secret-kind', worker: SECRET.workers[0] },
      { kind: 'refused', atMs: 1, reason: 'admission' },
      { kind: 'operation-began', op: 1, job: String(SECRET.jobs[0]), attempt: 1, worker: 1 },
      { kind: 'worker-retired', worker: 1, limit: 7, attribution: 'none' },
      // Readable, with values that the recorder refuses: a secret code, a missing count and a
      // secret identity.
      { kind: 'job-ended', job: SECRET.jobs[1], cause: SECRET.text, shutdown: false },
      { kind: 'worker-ready', worker: -SECRET.workers[1]! },
    ];
    const { recorder } = testRecorder();
    const s = supervisorSink<unknown>(recorder);
    for (const e of events) expect(() => s.sink(e)).not.toThrow();
    expect(s.stats()).toEqual({ events: 2, unreadable: 9, overflow: 0 });
    const stats = recorder.stats();
    // Nine unreadable events, then the end and its contributor count, then the worker ready.
    expect(stats.loss.refused).toBe(12);
    expect(stats.kept).toBe(0);
    const trace = collect(recorder);
    expect(reconcile(trace).findings.map((f) => f.code)).toEqual(['records-refused']);
    const outputs = [JSON.stringify(stats), JSON.stringify(trace), JSON.stringify(s.stats())];
    const secrets = {
      strings: [SECRET.text, SECRET.path, 'zq-secret-kind'],
      numbers: [...SECRET.jobs, ...SECRET.workers],
    };
    for (const text of outputs) expect(disclosureCount(text, secrets)).toBe(0);
  });

  test('extra fields on an event never reach a record', () => {
    const extra = {
      kind: 'worker-ready',
      atMs: 1,
      worker: 1,
      tenant: SECRET.tenant,
      path: SECRET.path,
    };
    const { trace } = traceOf([extra]);
    expect(trace.events).toHaveLength(1);
    expect(
      disclosureCount(JSON.stringify(trace), { strings: [SECRET.path], numbers: [SECRET.tenant] })
    ).toBe(0);
  });
});

describe('owner metrics', () => {
  test('the real telemetry counts a sink that throws as a lost event, and never one of ours', async () => {
    const { counters, records } = await supervisorCounters();
    const throwing = supervisorTelemetry(() => {
      throw new Error('zq-secret');
    });
    throwing.emit({ kind: 'worker-ready', atMs: 1, worker: 1 });
    const lost = {
      ...counters,
      supervisor: throwing.snapshot({
        residents: 1,
        activeOperations: 0,
        jobs: 0,
        unconfirmedReclaims: 0,
      }),
    };
    const p = projectSupervisor(lost, records, { maxWorkers: 2 });
    expect(
      p.status !== 'refused' &&
        p.parts.supervisor.status !== 'refused' &&
        p.parts.supervisor.rules.find((r) => r.id === 'supervisor.observer-delivered')?.outcome
    ).toBe('fail');

    const { recorder } = testRecorder();
    const ours = supervisorTelemetry(supervisorSink<never>(recorder).sink);
    for (const e of [{ kind: 'zq' }, ...lifecycle()]) ours.emit(e as SupervisorEvent);
    expect(
      ours.snapshot({ residents: 0, activeOperations: 0, jobs: 0, unconfirmedReclaims: 0 }).events
        .observerFailures
    ).toBe(0);
  });

  test('the residency sink records real steps, and a throwing sink fails the residency loss rule', async () => {
    const { recorder } = testRecorder();
    const s = residencySink<unknown>(recorder);
    const manager = await residencyRun(s.sink);
    const trace = collect(recorder);
    expect(s.stats().unreadable).toBe(0);
    expect(trace.loss.refused).toBe(0);
    const steps = trace.events.filter((e) => e.kind === 'residency-step').map((e) => e.code);
    expect(steps).toEqual(
      expect.arrayContaining(['activate-begin', 'evict-begin', 'checkpoint-durable', 'refused'])
    );
    expect(trace.events.filter((e) => e.kind === 'refuse').map((e) => [e.author, e.code])).toEqual([
      ['residency', 'unknown-session'],
    ]);
    const healthy = projectCounters(residencySpec(2), manager.counters());
    expect(healthy.status !== 'refused' && healthy.rules.every((r) => r.outcome === 'pass')).toBe(
      true
    );

    const broken = await residencyRun(() => {
      throw new Error('zq-secret');
    });
    const p = projectCounters(residencySpec(2), broken.counters());
    expect(p.status !== 'refused' && p.scalars.diagnosticFailures).toBeGreaterThan(0);
    expect(
      p.status !== 'refused' &&
        p.rules.find((r) => r.id === 'residency.diagnostics-delivered')?.outcome
    ).toBe('fail');
  });

  test('an unreadable residency event is refused and counted', () => {
    const { recorder } = testRecorder();
    const s = residencySink<unknown>(recorder);
    s.sink({ step: 'zq-secret-step', action: 1, reason: null, chargedBytes: 0 });
    s.sink({ action: 1 });
    s.sink(null);
    expect(s.stats()).toEqual({ events: 1, unreadable: 2, overflow: 0 });
    expect(recorder.stats().loss.refused).toBe(3);
    expect(
      disclosureCount(JSON.stringify(collect(recorder)), { strings: ['zq-secret-step'] })
    ).toBe(0);
  });
});

describe('operation time, memory and outside readings', () => {
  const kindValues = (trace: Collected, kind: string): (number | null)[] =>
    trace.events.filter((e) => e.kind === kind).map((e) => e.value);

  test('zero and positive durations survive absent CPU and memory readings', () => {
    for (const elapsedMs of [0, 1]) {
      const events = lifecycle().map((e) =>
        e.kind === 'operation-ended' && e.op === 3 ? { ...e, elapsedMs } : e
      );
      const { trace } = traceOf(events);
      expect(kindValues(trace, 'elapsed')).toEqual([6, 1, elapsedMs, 4]);
      expect(reconcile(trace).totals.elapsedUnavailable).toBe(0);
    }
  });

  test('each reading maps to its own kind, and a missing operation record has no elapsed time', () => {
    const { trace } = traceOf(lifecycle());
    // The checkpoint has no CPU and no sampled peak, as a missing record reports: unavailable.
    expect(kindValues(trace, 'elapsed')).toEqual([6, 1, null, 4]);
    expect(kindValues(trace, 'memory-sampled')).toEqual([8 * MIB, 1024 * MIB]);
    expect(kindValues(trace, 'memory-peak')).toEqual([1024 * MIB, 9 * MIB]);
    expect(kindValues(trace, 'worker-cpu')).toEqual([900, 1_000]);
    expect(kindValues(trace, 'pids-observed')).toEqual([2, 0]);
    expect(kindValues(trace, 'contributors')).toEqual([1, 1, 2, 1]);
    expect(kindValues(trace, 'shutdown')).toEqual([]);
    expect(reconcile(trace).totals).toMatchObject({
      memoryPeakMaxBytes: 1024 * MIB,
      peaksUnavailable: 0,
      elapsedUnavailable: 1,
    });
  });

  test('a sampled peak above the high-water mark, or a mark above the proven limit, is a finding', () => {
    const lowMark = lifecycle().map((e) =>
      e.kind === 'worker-retired' && e.worker === 1 ? { ...e, peakMemoryBytes: 4 * MIB } : e
    );
    expect(reconcile(traceOf(lowMark).trace).findings.map((f) => f.code)).toEqual([
      'memory-sample-above-peak',
    ]);
    const trace = traceOf(lifecycle()).trace;
    expect(reconcile(trace, { memoryLimitBytes: 1024 * MIB }).findings).toEqual([]);
    expect(reconcile(trace, { memoryLimitBytes: 512 * MIB }).findings.map((f) => f.code)).toEqual([
      'memory-over-limit',
    ]);
    // Without its outside reading, a retired worker counts as unavailable, never as zero.
    const noMark = lifecycle().map((e) =>
      e.kind === 'worker-retired' && e.worker === 1 ? { ...e, peakMemoryBytes: null } : e
    );
    expect(reconcile(traceOf(noMark).trace).totals).toMatchObject({ peaksUnavailable: 1 });
  });

  test('a worker record of its own memory proves nothing', () => {
    const { recorder } = testRecorder();
    recorder.record({ author: 'worker', kind: 'memory-sampled', worker: 1, value: 64 * MIB });
    recorder.record({ author: 'supervisor', kind: 'memory-peak', worker: 1, value: 8 * MIB });
    const r = reconcile(collect(recorder));
    expect(r.findings).toEqual([]);
    expect(r.totals.memoryPeakMaxBytes).toBe(8 * MIB);
  });

  test('a shutdown end is marked; a preemption needs a job that started', () => {
    const events: SupervisorEvent[] = [
      ...lifecycle().slice(0, 5),
      { kind: 'preempted', atMs: 4, job: 1 },
      ...lifecycle().slice(5, 7),
      { kind: 'preempted', atMs: 10, job: 9 },
      { kind: 'job-ended', atMs: 10, job: 9, cause: 'cancelled', contributors: 1, shutdown: true },
    ];
    const { trace, stats } = traceOf(events);
    expect(stats.unreadable).toBe(0);
    expect(trace.events.filter((e) => e.kind === 'shutdown')).toHaveLength(1);
    expect(trace.events.filter((e) => e.kind === 'preempt')).toHaveLength(2);
    expect(reconcile(trace).findings.map((f) => f.code)).toEqual(['preempt-unstarted']);
  });
});
