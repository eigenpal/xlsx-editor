// The diagnostics over the real `WorkbookSupervisor`, with real admission, residency and
// transport code and the supervisor's own in-process worker doubles
// (`openspec/changes/server-workbook-calculation/diagnostics.md`, "Account for each boundary" and
// "Local cases and expected diagnoses", cases 4 and 5; tasks 1.3 and 8.1). Every input is
// synthetic and tiny, every clock is manual, and no process starts. The live failure harness
// (task 1.4) stays with the parent.

import { describe, expect, test } from 'bun:test';

import {
  type FakeWorker,
  TINY,
  bytes,
  harness,
  recordingSink,
} from '../../packages/server/src/supervisor/__tests__/fakes.ts';
import {
  A,
  activate,
  calc,
  handoff,
  wait,
} from '../../packages/server/src/supervisor/__tests__/scenarios.ts';
import { createDiagnosticBridge } from './bridge.ts';
import { disclosureCount, exportRun, exportSpecs } from './declassify.ts';
import { createRunNamespace, type RunNamespace } from './namespace.ts';
import { ownerEvidence } from './owner.ts';
import { projectSupervisor } from './projection.ts';
import { collect, createRecorder, type Recorder, type RecorderOptions } from './recorder.ts';
import { reconcile, type ReconcileOptions } from './reconcile.ts';
import { residencySink, supervisorSink } from './sinks.ts';
import { SECRET } from './test-support.ts';

const MIB = 1024 * 1024;
const MAX_WORKERS = 2;

/** Raw identities that must never reach an output. */
const KEY = Object.freeze({
  tenant: SECRET.tenant,
  workbook: SECRET.workbook,
  session: SECRET.jobs[0]!,
});
const KEY2 = Object.freeze({
  tenant: SECRET.tenant + 1,
  workbook: SECRET.workbook + 1,
  session: SECRET.jobs[1]!,
});
const REQUESTS = SECRET.attempts;
const REVISIONS = SECRET.workers;
const RAW = [
  KEY.tenant,
  KEY.workbook,
  KEY.session,
  KEY2.tenant,
  KEY2.workbook,
  KEY2.session,
  ...REQUESTS,
  ...REVISIONS,
];

/** A compute handler that runs until its signal aborts. */
function waitForAbort({ signal }: { signal: AbortSignal }): Promise<void> {
  return new Promise((_, reject) => {
    if (signal.aborted) reject(new Error('aborted'));
    signal.addEventListener('abort', () => reject(new Error('aborted')), { once: true });
  });
}

type Harness = ReturnType<typeof harness>;

interface Run {
  readonly h: Harness;
  readonly recorder: Recorder;
  readonly sup: ReturnType<typeof supervisorSink>;
  readonly res: ReturnType<typeof residencySink>;
  readonly namespace: RunNamespace;
}

/**
 * The real supervisor with both diagnostic sinks. The recorder reads the supervisor clock, as the
 * parent wiring must. `wrap` can replace a sink, for example with one that throws.
 */
function run(
  options: {
    readonly recorder?: Omit<RecorderOptions, 'clocks'>;
    readonly limits?: typeof TINY;
    readonly wrap?: {
      readonly onEvent?: (sink: (e: unknown) => void) => (e: unknown) => void;
      readonly onResidencyEvent?: (sink: (e: unknown) => void) => (e: unknown) => void;
    };
  } = {}
): Run {
  let now = (): number => 0;
  const other = (): number => 0;
  const namespace = options.recorder?.namespace ?? createRunNamespace();
  const recorder = createRecorder({
    ...options.recorder,
    namespace,
    clocks: { supervisor: () => now(), worker: other, client: other, harness: other },
  });
  const sup = supervisorSink(recorder);
  const res = residencySink(recorder);
  const h = harness(
    { compute: waitForAbort },
    {
      handoff: async () => ({ kind: 'handed-off' }) as const,
      ...(options.limits === undefined ? {} : { limits: options.limits }),
      onEvent: options.wrap?.onEvent?.(sup.sink) ?? sup.sink,
      onResidencyEvent: options.wrap?.onResidencyEvent?.(res.sink) ?? res.sink,
    }
  );
  now = () => h.clock.now();
  return { h, recorder, sup, res, namespace };
}

async function open(
  h: Harness,
  key: { readonly tenant: number; readonly workbook: number; readonly session: number }
) {
  const opened = h.supervisor.open(key);
  await h.exec.flush();
  const result = await opened;
  await h.exec.flush();
  return result;
}

/**
 * One workbook: an edit completes, a running calculation is cancelled by its client, and a
 * running calculation is preempted by an edit that then completes. Returns what each client saw.
 */
async function serveCancelPreempt(h: Harness): Promise<string[]> {
  expect((await open(h, KEY)).ok).toBe(true);
  const sinks = [recordingSink(), recordingSink(), recordingSink(), recordingSink()] as const;
  h.supervisor.submit({
    kind: 'echo',
    ...KEY,
    request: REQUESTS[0]!,
    revision: REVISIONS[0]!,
    body: bytes(40, 7),
    sink: sinks[0].sink,
  });
  await h.advance(100);
  const calc = { kind: 'compute', ...KEY, revision: REVISIONS[0]! } as const;
  h.supervisor.submit({ ...calc, request: REQUESTS[1]!, sink: sinks[1].sink });
  await h.advance(100);
  h.supervisor.cancel(KEY.session, REQUESTS[1]!);
  await h.advance(100);
  h.supervisor.submit({ ...calc, request: REQUESTS[2]!, sink: sinks[2].sink });
  await h.advance(100);
  h.supervisor.submit({
    kind: 'echo',
    ...KEY,
    request: REQUESTS[3]!,
    revision: REVISIONS[0]!,
    body: bytes(12, 3),
    sink: sinks[3].sink,
  });
  await h.advance(200);
  return sinks.map((s) => s.ended.map((e) => e.cause).join(','));
}

/** Closes the supervisor, so every worker retires with its outside readings. */
async function shutdown(h: Harness): Promise<void> {
  const closed = h.supervisor.close();
  await h.advance(200);
  await closed;
}

/** Reconciles the trace with the owner evidence of the run, unless `options` gives other. */
function evidence(r: Run, options: ReconcileOptions = {}) {
  const trace = collect(r.recorder);
  const owner = ownerEvidence(r.h.supervisor.counters(), r.h.supervisor.records(), r.namespace);
  const reconciliation = reconcile(trace, { owner, ...options });
  const supervisor = projectSupervisor(r.h.supervisor.counters(), r.h.supervisor.records(), {
    maxWorkers: MAX_WORKERS,
  });
  const s = r.sup.stats();
  const t = r.res.stats();
  const sinks = {
    events: s.events + t.events,
    unreadable: s.unreadable + t.unreadable,
    overflow: s.overflow + t.overflow,
  };
  const out = exportRun(exportSpecs(MAX_WORKERS), {
    reconciliation,
    loss: trace.loss,
    isolation: null,
    supervisor,
    sinks,
  });
  return { trace, reconciliation, supervisor, out, sinks };
}

const kinds = (trace: ReturnType<typeof collect>, kind: string) =>
  trace.events.filter((e) => e.kind === kind);

describe('the real supervisor with both sinks', () => {
  test('serve, cancel and preempt reconcile complete, pass every rule and disclose nothing', async () => {
    const r = run();
    expect(await serveCancelPreempt(r.h)).toEqual([
      'completed',
      'cancelled',
      'cancelled',
      'completed',
    ]);
    await shutdown(r.h);
    const { trace, reconciliation, supervisor, out, sinks } = evidence(r, {
      memoryLimitBytes: 1024 * MIB,
    });
    expect(reconciliation.findings).toEqual([]);
    expect(reconciliation.complete).toBe(true);
    expect(sinks).toMatchObject({ unreadable: 0, overflow: 0 });
    expect(r.res.stats().events).toBeGreaterThan(0);
    // The preempted calculation started, and the trace names it without a replacement.
    expect(kinds(trace, 'preempt')).toHaveLength(1);
    // Outside readings: one sampled peak per operation, and one high-water mark per worker.
    expect(kinds(trace, 'memory-peak')).toHaveLength(1);
    expect(reconciliation.totals).toMatchObject({
      memoryPeakMaxBytes: 8 * MIB,
      peaksUnavailable: 0,
      elapsedUnavailable: 0,
      workerRecords: 0,
    });
    // Every job ended with the cause its client saw; worker evidence is unavailable, not zero.
    expect(reconciliation.jobs.map((j) => j.end)).toEqual([
      'completed',
      'cancelled',
      'cancelled',
      'completed',
    ]);
    expect(reconciliation.jobs.every((j) => j.workerEvidence === 'unavailable')).toBe(true);
    if (supervisor.status === 'refused') throw new Error('refused');
    expect(supervisor.status).toBe('complete');
    for (const part of Object.values(supervisor.parts)) {
      if (part.status === 'refused') throw new Error('refused');
      // Counter rules and record rules alike.
      expect(part.rules.filter((x) => x.outcome !== 'pass')).toEqual([]);
    }
    expect(supervisor.cross.every((x) => x.outcome === 'pass')).toBe(true);
    if (!out.ok) throw new Error(out.reason);
    expect((JSON.parse(out.json) as { complete: boolean }).complete).toBe(true);
    // No raw identity reaches the trace, the projection or the export.
    for (const text of [JSON.stringify(trace), JSON.stringify(supervisor), JSON.stringify(out)])
      expect(disclosureCount(text, { numbers: RAW })).toBe(0);
  });

  test('a second workbook still serves after a lost worker; pids are observed, never a cause', async () => {
    const r = run();
    expect((await open(r.h, KEY)).ok).toBe(true);
    expect((await open(r.h, KEY2)).ok).toBe(true);
    const lost = recordingSink();
    r.h.supervisor.submit({
      kind: 'compute',
      ...KEY,
      request: REQUESTS[0]!,
      revision: REVISIONS[0]!,
      sink: lost.sink,
    });
    await r.h.advance(100);
    const worker = r.h.exec.workers[0] as FakeWorker;
    worker.pidsEvents = 3;
    worker.crash('worker-lost');
    await r.h.advance(100);
    const other = recordingSink();
    r.h.supervisor.submit({
      kind: 'echo',
      ...KEY2,
      request: REQUESTS[1]!,
      revision: REVISIONS[1]!,
      body: bytes(5),
      sink: other.sink,
    });
    await r.h.advance(100);
    expect(lost.ended[0]?.cause).toBe('lost');
    expect(other.ended[0]?.cause).toBe('completed');
    const { trace, reconciliation } = evidence(r);
    expect(reconciliation.findings).toEqual([]);
    expect(kinds(trace, 'limit-event')).toEqual([]);
    expect(kinds(trace, 'pids-observed').map((e) => e.value)).toEqual([3]);
    const lostJob = reconciliation.jobs[0]!;
    expect(lostJob).toMatchObject({ end: 'lost', provenExit: 'worker-lost' });
    // The phase and attempt of each job come from its owner record, which survives the loss.
    const owned = r.h.supervisor.records().map((x) => [x.cause, x.attempt, x.phase]);
    expect(owned).toEqual([
      ['lost', 1, 'calculating'],
      ['completed', 1, 'validating'],
    ]);
    expect(reconciliation.jobs.map((j) => [j.end, j.lastAttempt, j.lastPhase])).toEqual(owned);
  });

  test('a retry after a lost worker keeps the owner attempt number on its new job', async () => {
    const r = run();
    expect((await open(r.h, KEY)).ok).toBe(true);
    const calc = () => {
      const out = recordingSink();
      r.h.supervisor.submit({
        kind: 'compute',
        ...KEY,
        request: REQUESTS[0]!,
        revision: REVISIONS[0]!,
        sink: out.sink,
      });
      return out;
    };
    const first = calc();
    await r.h.advance(100);
    (r.h.exec.workers[0] as FakeWorker).crash('worker-lost');
    await r.h.advance(100);
    expect(first.ended[0]?.cause).toBe('lost');
    expect((await open(r.h, KEY)).ok).toBe(true);
    const second = calc();
    await r.h.advance(100);
    r.h.supervisor.cancel(KEY.session, REQUESTS[0]!);
    await shutdown(r.h);
    expect(second.ended[0]?.cause).toBe('cancelled');
    // Admission retries the same input as a new job: attempt 2, naming the lost job.
    const records = r.h.supervisor.records();
    expect(records.map((x) => [x.cause, x.attempt, x.retryOf === records[0]!.job])).toEqual([
      ['lost', 1, false],
      ['cancelled', 2, true],
    ]);
    const counters = r.h.supervisor.counters();
    const trace = collect(r.recorder);
    const reconcileWith = (list: unknown) =>
      reconcile(trace, { owner: ownerEvidence(counters, list, r.namespace) });
    const joined = reconcileWith(records);
    expect(joined.findings).toEqual([]);
    // Each job traced one attempt. The verified owner number is kept, not the trace position.
    expect(joined.jobs.map((j) => [j.attempts, j.lastAttempt, j.lastAttemptSource])).toEqual([
      [1, 1, 'owner'],
      [1, 2, 'owner'],
    ]);
    // A retry that names itself, an untraced job, or a different operation attempt contradicts the trace.
    const retry = (patch: object) => [records[0]!, { ...records[1]!, ...patch }];
    for (const patch of [{ retryOf: records[1]!.job }, { retryOf: 999 }])
      expect(reconcileWith(retry(patch)).findings.map((f) => f.code)).toEqual([
        'owner-record-mismatch',
      ]);
    const lower = [{ ...records[0]!, attempt: 2 }, records[1]!];
    expect(reconcileWith(lower).findings.map((f) => f.code)).toContain('owner-record-mismatch');
    // Without the owner, no phase is known and no attempt is claimed.
    expect(reconcile(trace).jobs.map((j) => [j.lastAttempt, j.lastAttemptSource])).toEqual([
      [null, null],
      [null, null],
    ]);
  });

  test('a retry of a withdrawn job keeps its attempt number and passes', async () => {
    const r = run();
    expect((await open(r.h, KEY)).ok).toBe(true);
    const calc = () => {
      const out = recordingSink();
      r.h.supervisor.submit({
        kind: 'compute',
        ...KEY,
        request: REQUESTS[0]!,
        revision: REVISIONS[0]!,
        sink: out.sink,
      });
      return out;
    };
    // The client cancels the same request twice: each cancel returns the attempt.
    const ends: string[] = [];
    for (let i = 0; i < 2; i += 1) {
      const out = calc();
      await r.h.advance(125);
      r.h.supervisor.cancel(KEY.session, REQUESTS[0]!);
      await r.h.advance(20);
      ends.push(out.ended[0]!.cause);
    }
    await shutdown(r.h);
    expect(ends).toEqual(['cancelled', 'cancelled']);
    const records = r.h.supervisor.records();
    expect(records.map((x) => [x.attempt, x.retryOf === records[0]!.job])).toEqual([
      [1, false],
      [1, true],
    ]);
    const { reconciliation, out } = evidence(r);
    expect(reconciliation.findings).toEqual([]);
    expect(out.ok && (JSON.parse(out.json) as { complete: boolean }).complete).toBe(true);
  });

  function delayedComputations(held: number) {
    let calls = 0;
    let now = () => 0;
    const bridge = createDiagnosticBridge({ maxWorkers: MAX_WORKERS, clock: () => now() });
    const h = harness(
      {
        async compute(ctx) {
          if (calls++ < held) await wait(ctx);
        },
      },
      { handoff, onEvent: bridge.onEvent, onResidencyEvent: bridge.onResidencyEvent }
    );
    now = () => h.clock.now();
    return { h, bridge };
  }

  test('a pending request can lose its tentative attempt before dispatch', async () => {
    const { h, bridge } = delayedComputations(1);
    await activate(h);
    calc(h, 1, 1);
    await h.advance(125);
    h.supervisor.cancel(A.session, 1);
    calc(h, 2, 1);
    h.supervisor.cancel(A.session, 2);
    await h.exec.flush();
    await h.advance(125);
    const retry = calc(h, 2, 1);
    await h.exec.flush();
    await h.advance(125);
    expect(retry.out.ended[0]?.cause).toBe('completed');
    await shutdown(h);
    const records = h.supervisor.records();
    expect(records[0]!.attempt).toBe(2);
    expect(records[2]).toMatchObject({ retryOf: records[0]!.job, attempt: 1 });
    const result = bridge.finish({ counters: h.supervisor.counters(), records });
    expect(result.summary.findings).toEqual([]);
    expect(result.summary.pass).toBe(true);
  });

  for (const next of ['complete', 'coalesce'] as const) {
    test(`a retry after a shared input change uses its own attempt number (${next})`, async () => {
      const coalesce = next === 'coalesce';
      const { h, bridge } = delayedComputations(coalesce ? 3 : 2);
      await activate(h);
      const first = calc(h, 1, 1);
      await h.advance(125);
      h.exec.workers[0]!.crash('worker-lost');
      await h.advance(20);
      expect(first.out.ended[0]?.cause).toBe('lost');
      await activate(h);
      const second = calc(h, 1, 1);
      await h.advance(125);
      h.supervisor.cancel(A.session, 1);
      await h.exec.flush();
      expect(second.out.ended[0]?.cause).toBe('cancelled');
      const held = calc(h, 2, 1);
      await h.advance(125);
      if (coalesce) h.supervisor.cancel(A.session, 2);
      else expect(held.out.ended[0]?.cause).toBe('completed');
      const retry = calc(h, 1, 1);
      if (coalesce) calc(h, 4, 2);
      await h.exec.flush();
      await h.advance(125);
      expect(retry.out.ended[0]?.cause).toBe('completed');
      await shutdown(h);
      const records = h.supervisor.records();
      expect(records.map((r) => r.attempt)).toEqual([1, 2, 2, 1]);
      expect(records[3]!.contributors).toBe(coalesce ? 2 : 1);
      expect(records[3]!.retryOf).toBe(records[1]!.job);
      const result = bridge.finish({ counters: h.supervisor.counters(), records });
      expect(result.summary.findings).toEqual([]);
      expect(result.reconciliation.jobs[3]!.lastAttempt).toBe(1);
      expect(result.summary.pass).toBe(true);
    });
  }

  test('an elapsed-time CPU charge keeps its fraction in its two fields only', async () => {
    const r = run();
    expect((await open(r.h, KEY)).ok).toBe(true);
    const lost = recordingSink();
    r.h.supervisor.submit({
      kind: 'compute',
      ...KEY,
      request: REQUESTS[0]!,
      revision: REVISIONS[0]!,
      sink: lost.sink,
    });
    // A loss without a final CPU reading: admission charges the run time, 145.0625 ms.
    await r.h.advance(125.0625);
    (r.h.exec.workers[0] as FakeWorker).crash('worker-lost');
    await r.h.advance(20);
    expect(lost.ended[0]?.cause).toBe('lost');
    await shutdown(r.h);
    const counters = r.h.supervisor.counters();
    const records = r.h.supervisor.records();
    expect(counters.admission.events.cpuDiscardedMicros).toBe(145062.5);
    expect(records[0]!.cpuJobMicros).toBe(145062.5);
    const { reconciliation, supervisor, out } = evidence(r);
    expect(supervisor.status).toBe('complete');
    expect(reconciliation.findings).toEqual([]);
    // The export keeps the fraction.
    expect(out.ok && out.json.includes('"cpuDiscardedMicros":145062.5')).toBe(true);
    // Any other counter or field with a fraction, and a value past the safe range, refuses.
    const project = (admission: object, list: unknown) =>
      projectSupervisor({ ...counters, admission }, list, { maxWorkers: MAX_WORKERS }).status;
    const a = counters.admission;
    const events = (patch: object) => ({ ...a, events: { ...a.events, ...patch } });
    const job = (patch: object) => [{ ...records[0]!, ...patch }];
    expect(project(a, records)).toBe('complete');
    for (const v of [-0.5, Number.NaN, Number.POSITIVE_INFINITY, 2 ** 53 + 2])
      expect(project(events({ cpuDiscardedMicros: v }), records)).toBe('refused');
    expect(project(events({ cpuUsefulMicros: 0.5 }), records)).toBe('refused');
    expect(project(a, job({ cpuAttemptMicros: 0.5 }))).toBe('refused');
    expect(project(a, job({ cpuJobMicros: -1 }))).toBe('refused');
  });

  test('an owner job record that the trace contradicts or lacks is a finding', async () => {
    const r = run();
    expect((await open(r.h, KEY)).ok).toBe(true);
    const out = recordingSink();
    r.h.supervisor.submit({
      kind: 'echo',
      ...KEY,
      request: REQUESTS[0]!,
      revision: REVISIONS[0]!,
      body: bytes(5),
      sink: out.sink,
    });
    await r.h.advance(100);
    expect(out.ended[0]?.cause).toBe('completed');
    const counters = r.h.supervisor.counters();
    const records = r.h.supervisor.records();
    const trace = collect(r.recorder);
    const codes = (owner: ReturnType<typeof ownerEvidence>) =>
      reconcile(trace, { owner }).findings.map((f) => f.code);
    expect(codes(ownerEvidence(counters, records, r.namespace))).toEqual([]);
    // Another end cause, another attempt, no record, or an unreadable list.
    const changed = (patch: object) => [{ ...records[0]!, ...patch }];
    expect(codes(ownerEvidence(counters, changed({ cause: 'failed' }), r.namespace))).toEqual([
      'owner-record-mismatch',
    ]);
    expect(codes(ownerEvidence(counters, changed({ attempt: 7 }), r.namespace))).toEqual([
      'owner-record-mismatch',
    ]);
    expect(codes(ownerEvidence(counters, [], r.namespace))).toEqual(['owner-record-missing']);
    expect(codes(ownerEvidence(counters, [records[0], records[0]], r.namespace))).toEqual([
      'owner-record-mismatch',
    ]);
    expect(codes(ownerEvidence(counters, changed({ phase: 'unknown' }), r.namespace))).toEqual([
      'owner-count-unavailable',
    ]);
    // An owner count that the trace does not match, or cannot be read.
    const more = {
      ...counters,
      supervisor: {
        ...counters.supervisor,
        events: { ...counters.supervisor.events, jobsEnded: 2 },
      },
    };
    expect(codes(ownerEvidence(more, records, r.namespace))).toEqual(['owner-count-mismatch']);
    expect(codes(ownerEvidence({}, records, r.namespace))).toEqual(['owner-count-unavailable']);
  });

  test('a memory limit is attributed from the outside event; a lower proven limit fails containment', async () => {
    const r = run();
    expect((await open(r.h, KEY)).ok).toBe(true);
    const out = recordingSink();
    r.h.supervisor.submit({
      kind: 'compute',
      ...KEY,
      request: REQUESTS[0]!,
      revision: REVISIONS[0]!,
      sink: out.sink,
    });
    await r.h.advance(100);
    (r.h.exec.workers[0] as FakeWorker).crash('memory-limit');
    await r.h.advance(100);
    expect(out.ended[0]?.cause).toBe('memory-limit');
    const trace = collect(r.recorder);
    const proven = reconcile(trace, { memoryLimitBytes: 1024 * MIB });
    expect(proven.findings).toEqual([]);
    expect(proven.jobs[0]).toMatchObject({ end: 'memory-limit', provenExit: 'memory-limit' });
    // The same trace against a smaller proven limit: the high-water mark breaks containment.
    const contained = reconcile(trace, { memoryLimitBytes: 4 * MIB });
    expect(contained.findings.map((f) => f.code)).toEqual(['memory-over-limit']);
    expect(() => reconcile(trace, { memoryLimitBytes: 0 })).toThrow(TypeError);
  });

  test('a CPU watchdog kill ends the job as a CPU limit, proven by the outside event', async () => {
    const r = run();
    expect((await open(r.h, KEY)).ok).toBe(true);
    const out = recordingSink();
    r.h.supervisor.submit({
      kind: 'compute',
      ...KEY,
      request: REQUESTS[0]!,
      revision: REVISIONS[0]!,
      sink: out.sink,
    });
    await r.h.advance(100);
    (r.h.exec.workers[0] as FakeWorker).burn(30_000_000);
    await r.h.advance(100);
    expect(out.ended[0]?.cause).toBe('cpu-limit');
    const { trace, reconciliation } = evidence(r);
    expect(reconciliation.findings).toEqual([]);
    expect(kinds(trace, 'limit-event').map((e) => e.code)).toEqual(['cpu']);
    expect(kinds(trace, 'worker-cpu').length).toBe(1);
  });

  test('a queued calculation that expires has a queue wait to its end and no run', async () => {
    // Short deadlines, and a blocked receiver time past them, so the held link is not a loss.
    const r = run({
      limits: {
        ...TINY,
        admission: { jobElapsedMs: 2_000, queueExpiryMs: 1_000 },
        transport: { ...TINY.transport, blockedReceiverMs: 5_000 },
        supervisor: { ...TINY.supervisor, maintenanceElapsedMs: 1_000 },
      },
    });
    expect((await open(r.h, KEY)).ok).toBe(true);
    const first = recordingSink();
    r.h.supervisor.submit({
      kind: 'echo',
      ...KEY,
      request: REQUESTS[0]!,
      revision: REVISIONS[0]!,
      body: bytes(4),
      sink: first.sink,
    });
    // Hold delivery toward the worker, so the edit holds the slot and the calculation waits.
    (r.h.exec.workers[0] as FakeWorker).pair.hold('b', true);
    const later = recordingSink();
    r.h.supervisor.submit({
      kind: 'compute',
      ...KEY,
      request: REQUESTS[1]!,
      revision: REVISIONS[0]!,
      sink: later.sink,
    });
    await r.h.advance(1_200);
    expect(later.ended[0]?.cause).toBe('expired');
    const records = r.h.supervisor.records();
    const expired = records.find((x) => x.cause === 'expired');
    expect(expired?.startedAtMs).toBeUndefined();
    expect(expired?.runMs).toBe(0);
    expect(expired?.queueWaitMs).toBe(expired!.endedAtMs - expired!.enqueuedAtMs);
    const { supervisor } = evidence(r);
    if (supervisor.status === 'refused') throw new Error('refused');
    const admission = supervisor.parts.admission;
    if (admission.status === 'refused') throw new Error('refused');
    const rules = admission.rules;
    for (const id of [
      'admission.queue-wait-to-end',
      'admission.queue-wait-to-start',
      'admission.run-to-end',
      'admission.elapsed-covers-run',
    ])
      expect(rules.find((x) => x.id === id)?.outcome).toBe('pass');
  });
});

describe('missing data stays unavailable', () => {
  test('a worker without an outside memory reading fails its launch and has no peak', async () => {
    const r = run();
    r.h.exec.scripts.push({ sampledMemoryBytes: null });
    const opening = r.h.supervisor.open(KEY);
    // The launch waits for its first outside reading, within `firstSampleMs`, then fails.
    await r.h.advance(2_000);
    expect((await opening).ok).toBe(false);
    const { trace, reconciliation } = evidence(r);
    expect(kinds(trace, 'retire').map((e) => e.code)).toEqual(['launch-failed']);
    expect(kinds(trace, 'memory-peak')).toEqual([]);
    expect(reconciliation.totals).toMatchObject({ memoryPeakMaxBytes: null, peaksUnavailable: 1 });
    expect(kinds(trace, 'refuse').length).toBeGreaterThan(0);
  });
});

describe('recorder failure keeps workbook results and watchdog behavior', () => {
  test('an exhausted recorder behind a blocked reader drops records, never results', async () => {
    const baseline = run();
    const expected = await serveCancelPreempt(baseline.h);
    const small = run({ recorder: { maxEvents: 6 } });
    // The reader takes one page and never acknowledges it.
    small.recorder.readPage();
    expect(await serveCancelPreempt(small.h)).toEqual(expected);
    expect(small.h.supervisor.counters().supervisor.operationEnds).toEqual(
      baseline.h.supervisor.counters().supervisor.operationEnds
    );
    expect(small.h.supervisor.counters().supervisor.events.observerFailures).toBe(0);
    const { reconciliation, out } = evidence(small);
    expect(reconciliation.findings.map((f) => f.code)).toContain('events-lost');
    if (!out.ok) throw new Error(out.reason);
    expect((JSON.parse(out.json) as { complete: boolean }).complete).toBe(false);
  });

  test('a supervisor or residency sink that throws is counted by its owner and makes the export incomplete', async () => {
    const throwing =
      (sink: (e: unknown) => void) =>
      (e: unknown): void => {
        sink(e);
        throw new Error(SECRET.text);
      };
    const baseline = run();
    const expected = await serveCancelPreempt(baseline.h);
    for (const wrap of [{ onEvent: throwing }, { onResidencyEvent: throwing }]) {
      const r = run({ wrap });
      expect(await serveCancelPreempt(r.h)).toEqual(expected);
      const counters = r.h.supervisor.counters();
      const lost =
        counters.supervisor.events.observerFailures + counters.residency.diagnosticFailures;
      expect(lost).toBeGreaterThan(0);
      const { out } = evidence(r);
      if (!out.ok) throw new Error(out.reason);
      expect((JSON.parse(out.json) as { complete: boolean }).complete).toBe(false);
      expect(disclosureCount(JSON.stringify(out), { strings: [SECRET.text] })).toBe(0);
    }
  });
});
