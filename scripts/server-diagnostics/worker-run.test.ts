// Worker-side measurement in a warm resident worker, in memory (task 8.1). The real executor,
// worker gate, capsule and production supervisor composer run with the metered test payload in
// this process, on the isolation owner's trusted in-memory host. Nothing starts a process, reads
// host state or writes a file. The metered records reach the bridge as one bounded image, the
// way a test-only control hook will deliver them one record at a time.

import { describe, expect, test } from 'bun:test';

import {
  FAST,
  FakeWorld,
  makeExecutor,
  testConfig,
} from '../../packages/server/src/isolation/__tests__/fake-host.ts';
import type { PayloadModule } from '../../packages/server/src/isolation/gate.ts';
import { layoutFor } from '../../packages/server/src/residency/region-store.ts';
import { MemoryStore } from '../../packages/server/src/supervisor/__tests__/fakes.ts';
import { resolveSupervisorLimits } from '../../packages/server/src/supervisor/limits.ts';
import { createProductionSupervisor } from '../../packages/server/src/supervisor/linux-port.ts';
import type { ResidencyEvent } from '../../packages/server/src/residency/manager-types.ts';
import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry.ts';
import type { CommandSink } from '../../packages/server/src/supervisor/supervisor-types.ts';
import { type BridgeOptions, bridgeDisclosure, createDiagnosticBridge } from './bridge.ts';
import { expectedWork, meteredRun } from './metered-payload.ts';
import { SECRET } from './test-support.ts';
import { type WorkerMeterOptions, createWorkerMeter } from './worker-meter.ts';

/** Tiny limits whose storage layout fits the in-memory store. */
const LIMITS = Object.freeze({
  residency: {
    activeStorageBytes: 16 * 1024,
    idleStorageBytes: 4 * 1024,
    saveSlotBytes: 16 * 1024,
    totalStorageBytes: 64 * 1024,
    ioChunkBytes: 1024,
  },
  supervisor: { residentReserveBytes: 16 * 1024 * 1024, computeBytes: 8 * 1024 * 1024 },
});
const KEY = Object.freeze({
  tenant: SECRET.tenant,
  workbook: SECRET.workbook,
  session: SECRET.jobs[0]!,
});
const [R1, R2, R3] = SECRET.attempts as [number, number, number];
const COUNT = 11;
const WAIT = 12;
const CASE_MS = 10_000;

const sleep = (ms: number) => new Promise<void>((r) => setTimeout(r, ms));
async function until(pred: () => boolean): Promise<boolean> {
  const end = Date.now() + CASE_MS;
  while (!pred()) {
    if (Date.now() > end) return false;
    await sleep(2);
  }
  return true;
}

function sink() {
  const out: { ended: string | null; sink: CommandSink } = {
    ended: null,
    sink: {
      async reply(reply) {
        for (;;) {
          const read = await reply.body.next();
          if (read.kind !== 'page') return;
          read.page.release();
        }
      },
      ended(end) {
        out.ended = end.cause;
      },
    },
  };
  return out;
}

/**
 * One warm worker: an edit, a counted calculation, and a calculation that its client cancels.
 * Then the supervisor and the executor close, and the meter image goes to the bridge.
 */
async function measuredRun(
  options: {
    readonly bridge?: Partial<BridgeOptions>;
    /** Cancel after the payload decides, before the runner delivers its answer. */
    readonly cancelAfter?: 'echo' | 'synthetic';
    readonly meter?: WorkerMeterOptions;
    readonly image?: (bytes: Uint8Array) => Uint8Array;
    /** The worker ordinal that the receiver gives the image. */
    readonly worker?: number;
    /** Supervisor events to withhold from the bridge, by kind. */
    readonly withhold?: string;
    /** Residency events to forward, by position from 0. */
    readonly residency?: (index: number) => boolean;
    /** Rewrites a supervisor event before the bridge reads it. */
    readonly rewrite?: (e: SupervisorEvent) => SupervisorEvent;
    /** Rewrites a residency event list entry: zero, one or more events to forward. */
    readonly residencyRewrite?: (e: ResidencyEvent) => ResidencyEvent[];
    /** Rewrites the owner job records. */
    readonly records?: (records: readonly unknown[]) => unknown;
  } = {}
) {
  const meter = createWorkerMeter(options.meter);
  const bridge = createDiagnosticBridge({ maxWorkers: 2, ...options.bridge });
  let residencyIndex = 0;
  const world = new FakeWorld();
  const measured = meteredRun(meter, options.cancelAfter);
  let cancelAfterReply: (() => void) | undefined;
  const payload: PayloadModule = {
    run: (control) =>
      measured({
        ...control,
        operations: (handler) =>
          control.operations(async (op) => {
            const outcome = await handler(op);
            if (op.job === 2) cancelAfterReply?.();
            return outcome;
          }),
      }),
  };
  world.faults.payload = options.cancelAfter ? payload : { run: measured };
  const config = testConfig(FAST);
  const executor = makeExecutor(world, config);
  const opened = await executor.open();
  if (!opened.ok) throw new Error(opened.reason);
  const limits = resolveSupervisorLimits(LIMITS);
  if (!limits.ok) throw new Error(limits.reason);
  const created = createProductionSupervisor({
    executor,
    store: new MemoryStore(layoutFor(limits.value.residency)),
    limits: LIMITS,
    handoff: async () => ({ kind: 'handed-off' }),
    onEvent: (e) => {
      if (e.kind !== options.withhold) bridge.onEvent(options.rewrite?.(e) ?? e);
    },
    onResidencyEvent: (e) => {
      if (!(options.residency?.(residencyIndex++) ?? true)) return;
      for (const r of options.residencyRewrite?.(e) ?? [e]) bridge.onResidencyEvent(r);
    },
  });
  if (!created.ok) throw new Error(created.reason);
  const s = created.value;
  const ends: (string | null)[] = [];
  expect((await s.open(KEY)).ok).toBe(true);
  const edit = sink();
  s.submit({
    kind: 'echo',
    ...KEY,
    request: R1,
    revision: 1,
    body: new Uint8Array(16),
    sink: edit.sink,
  });
  await until(() => edit.ended !== null);
  const count = sink();
  if (options.cancelAfter) cancelAfterReply = () => s.cancel(KEY.session, R2);
  s.submit({ kind: 'compute', ...KEY, request: R2, revision: COUNT, sink: count.sink });
  await until(() => count.ended !== null);
  ends.push(edit.ended, count.ended);
  if (!options.cancelAfter) {
    const wait = sink();
    s.submit({ kind: 'compute', ...KEY, request: R3, revision: WAIT, sink: wait.sink });
    await until(() => s.counters().supervisor.activeOperations === 1 && meter.stats().open === 1);
    s.cancel(KEY.session, R3);
    await until(() => wait.ended !== null);
    ends.push(wait.ended);
  }
  await s.close();
  await executor.close();
  const image = options.image ? options.image(meter.encode()) : meter.encode();
  const imageOk = bridge.ingestWorkerImage(image, options.worker);
  const result = bridge.finish({
    counters: s.counters(),
    records: options.records?.(s.records()) ?? s.records(),
    isolation: executor.snapshot(),
    memoryLimitBytes: config.profile.worker.memoryBytes,
  });
  return { ends, result, imageOk, meter };
}

describe('a warm metered worker in memory', () => {
  for (const cancelAfter of ['echo', 'synthetic'] as const) {
    test(`cancellation wins after the worker decides and before delivery (${cancelAfter})`, async () => {
      const { ends, result } = await measuredRun({ cancelAfter });
      expect(ends).toEqual(['completed', 'cancelled']);
      expect(result.summary).toMatchObject({
        pass: true,
        complete: true,
        findings: [],
        workerElapsedMeasured: 2,
      });
      expect(result.reconciliation.jobs[1]?.end).toBe('cancelled');
    });
  }

  test('every operation has its worker start and end, measured elapsed, and the oracle work', async () => {
    const { ends, result, imageOk } = await measuredRun();
    expect(ends).toEqual(['completed', 'completed', 'cancelled']);
    expect(imageOk).toBe(true);
    const { summary, reconciliation } = result;
    expect(summary).toMatchObject({
      pass: true,
      complete: true,
      findings: [],
      failedRules: [],
      workerRefused: 0,
      workerDropped: 0,
      workerImagesRefused: 0,
      workerElapsedUnavailable: 0,
      // Independent oracle: the counted branch reports 10 chunks of 10,000 units; the others none.
      // An echo runs no compute, so it reports no work.
      workerWorkUnits: expectedWork(COUNT) + expectedWork(WAIT),
    });
    // The worker saw every operation that the supervisor traced: the edit and both calculations.
    expect(summary.workerElapsedMeasured).toBe(summary.operationsTraced);
    expect(summary.operationsTraced).toBe(3);
    // Worker evidence is now measured for every job, and no longer named absent.
    expect(summary.unsupported).not.toContain('worker-records-absent');
    expect(reconciliation.jobs.every((j) => j.workerEvidence === 'measured')).toBe(true);
    expect(reconciliation.jobs.map((j) => j.end)).toEqual(['completed', 'completed', 'cancelled']);
    // No raw identity reaches either output.
    const raw = [KEY.tenant, KEY.workbook, KEY.session, R1, R2, R3];
    expect(bridgeDisclosure(result, { numbers: raw })).toBe(0);
  });

  test('a meter past its per-operation cap names the drop; the results do not change', async () => {
    const { ends, result } = await measuredRun({ meter: { perOperation: 4 } });
    expect(ends).toEqual(['completed', 'completed', 'cancelled']);
    expect(result.summary.pass).toBe(false);
    expect(result.summary.workerDropped).toBeGreaterThan(0);
    expect(result.summary.findings).toContain('worker-records-dropped');
    // The counted operation lost its end record, so its elapsed time is unavailable, not zero.
    expect(result.summary.workerElapsedUnavailable).toBe(1);
  });

  test('a tampered image is refused whole and named; nothing of it is kept', async () => {
    const { result, imageOk } = await measuredRun({
      image: (bytes) => {
        const copy = bytes.slice();
        new DataView(copy.buffer).setFloat64(8 * 9, 99, true);
        return copy;
      },
    });
    expect(imageOk).toBe(false);
    expect(result.summary).toMatchObject({ pass: false, workerRecords: 0, workerImagesRefused: 1 });
    expect(result.summary.findings).toContain('worker-image-refused');
    expect(result.summary.unsupported).toContain('worker-records-absent');
  });

  test('a blocked diagnostic reader drops records, never a result or a cancel', async () => {
    const { ends, result } = await measuredRun({ bridge: { blockedReader: true, maxEvents: 16 } });
    expect(ends).toEqual(['completed', 'completed', 'cancelled']);
    expect(result.summary).toMatchObject({ pass: false, complete: false });
    expect(result.summary.lostEvents).toBeGreaterThan(0);
    expect(result.summary.findings).toContain('events-lost');
  });

  test('a worker record joined to another attempt or worker fails the join', async () => {
    // The attempt of the first image record (header of 4 values, then kind, operation, attempt).
    const attempt = await measuredRun({
      image: (bytes) => {
        const copy = bytes.slice();
        new DataView(copy.buffer).setFloat64(8 * 6, 2, true);
        return copy;
      },
    });
    expect(attempt.result.summary).toMatchObject({ pass: false, findings: ['worker-op-mismatch'] });
    const worker = await measuredRun({ worker: 617 });
    expect(worker.result.summary).toMatchObject({ pass: false, findings: ['worker-op-mismatch'] });
  });

  test('an owner-counted event that the trace lacks fails the run', async () => {
    // The owner counted a retirement that the trace lacks, and the ready worker never retired.
    const retired = await measuredRun({ withhold: 'worker-retired' });
    expect(retired.result.summary).toMatchObject({
      pass: false,
      complete: false,
      findings: ['owner-count-mismatch', 'retire-unmatched'],
    });
    const residency = await measuredRun({ residency: (i) => i === 0 });
    expect(residency.result.summary.residencyEvents).toBe(1);
    expect(residency.result.summary).toMatchObject({
      pass: false,
      findings: ['owner-count-mismatch'],
    });
    const ready = await measuredRun({ withhold: 'worker-ready' });
    expect(ready.result.summary).toMatchObject({ pass: false, findings: ['worker-unready'] });
  });

  test('a residency event list that differs from the dispatched count fails the run', async () => {
    for (const residencyRewrite of [
      (e: ResidencyEvent) => (e.step.endsWith('released') ? [] : [e]),
      (e: ResidencyEvent) => (e.step === 'completed' ? [e, e] : [e]),
    ]) {
      const { result } = await measuredRun({ residencyRewrite });
      expect(result.summary).toMatchObject({ pass: false, findings: ['owner-count-mismatch'] });
    }
  });

  test('a retirement of another worker or with another cause fails the run', async () => {
    const elsewhere = await measuredRun({
      rewrite: (e) => (e.kind === 'worker-retired' ? { ...e, worker: 650 } : e),
    });
    expect(elsewhere.result.summary).toMatchObject({
      pass: false,
      findings: ['retire-unmatched'],
    });
    const cause = await measuredRun({
      rewrite: (e) => (e.kind === 'worker-retired' ? { ...e, cause: 'lost' } : e),
    });
    expect(cause.result.summary).toMatchObject({ pass: false, findings: ['owner-count-mismatch'] });
  });

  test('an operation end with another job or command than its begin is refused', async () => {
    const swap = (job: number) => (job === 1 ? 2 : job === 2 ? 1 : job);
    for (const rewrite of [
      (e: SupervisorEvent) => (e.kind === 'operation-ended' ? { ...e, job: 650 } : e),
      (e: SupervisorEvent) => (e.kind === 'operation-ended' ? { ...e, job: 0 } : e),
      (e: SupervisorEvent) =>
        e.kind === 'operation-ended' ? { ...e, command: 'checkpoint' as const } : e,
      (e: SupervisorEvent) => (e.kind === 'operation-began' ? { ...e, job: swap(e.job) } : e),
    ]) {
      const { result } = await measuredRun({ rewrite });
      expect(result.summary).toMatchObject({ pass: false, findings: ['records-refused'] });
      // The CPU of a contradicted operation is unavailable, never charged to a guessed job.
      expect(result.reconciliation.totals.cpuUsefulMicros).toBeNull();
    }
  });

  test('a duplicate owner job record fails the join', async () => {
    const { result } = await measuredRun({ records: (r) => [...r, r[0]] });
    expect(result.summary).toMatchObject({ pass: false, findings: ['owner-record-mismatch'] });
  });
});
