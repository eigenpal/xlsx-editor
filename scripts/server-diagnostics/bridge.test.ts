// The diagnostic bridge over the real `WorkbookSupervisor` with real admission, residency and
// transport code and the supervisor's own in-process worker doubles (diagnostics.md, "Local
// cases and expected diagnoses", cases 4 and 5; task 8.1). Manual clocks, tiny synthetic inputs,
// no process.

import { describe, expect, test } from 'bun:test';

import {
  type FakeWorker,
  bytes,
  harness,
  recordingSink,
} from '../../packages/server/src/supervisor/__tests__/fakes.ts';
import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry.ts';
import {
  type BridgeOptions,
  type BridgeResult,
  bridgeDisclosure,
  createDiagnosticBridge,
} from './bridge.ts';
import { DIAGNOSTIC_LIMITS } from './catalog.ts';
import { SECRET } from './test-support.ts';

const MIB = 1024 * 1024;
const KEY = Object.freeze({
  tenant: SECRET.tenant,
  workbook: SECRET.workbook,
  session: SECRET.jobs[0]!,
});
const [R1, R2, R3, R4] = SECRET.attempts as [number, number, number, number];
const REV = SECRET.workers[0]!;
const RAW = [KEY.tenant, KEY.workbook, KEY.session, R1, R2, R3, R4, REV];

function waitForAbort({ signal }: { signal: AbortSignal }): Promise<void> {
  return new Promise((_, reject) => {
    if (signal.aborted) reject(new Error('aborted'));
    signal.addEventListener('abort', () => reject(new Error('aborted')), { once: true });
  });
}

/** The real supervisor and one bridge. `residency: false` leaves the residency sink unwired. */
function setup(options: Partial<BridgeOptions> & { residency?: boolean } = {}) {
  let now = (): number => 0;
  const { residency = true, ...bridgeOptions } = options;
  const bridge = createDiagnosticBridge({ maxWorkers: 2, clock: () => now(), ...bridgeOptions });
  const h = harness(
    { compute: waitForAbort },
    {
      handoff: async () => ({ kind: 'handed-off' }) as const,
      onEvent: bridge.onEvent,
      ...(residency ? { onResidencyEvent: bridge.onResidencyEvent } : {}),
    }
  );
  now = () => h.clock.now();
  return { h, bridge };
}

type Harness = ReturnType<typeof harness>;

/** An edit completes, a running calculation is cancelled, the supervisor closes. */
async function run(h: Harness): Promise<string[]> {
  const opened = h.supervisor.open(KEY);
  await h.exec.flush();
  expect((await opened).ok).toBe(true);
  const edit = recordingSink();
  const calc = recordingSink();
  h.supervisor.submit({
    kind: 'echo',
    ...KEY,
    request: R1,
    revision: REV,
    body: bytes(16, 5),
    sink: edit.sink,
  });
  await h.advance(100);
  h.supervisor.submit({ kind: 'compute', ...KEY, request: R2, revision: REV, sink: calc.sink });
  await h.advance(100);
  h.supervisor.cancel(KEY.session, R2);
  await h.advance(100);
  const closed = h.supervisor.close();
  await h.advance(200);
  await closed;
  return [...edit.ended, ...calc.ended].map((e) => e.cause);
}

const finish = (
  h: Harness,
  bridge: ReturnType<typeof createDiagnosticBridge>,
  extra: { memoryLimitBytes?: number } = {}
): BridgeResult =>
  bridge.finish({ counters: h.supervisor.counters(), records: h.supervisor.records(), ...extra });

describe('a measured run through the bridge', () => {
  test('passes with every owner checked, and names only the evidence it lacks', async () => {
    const { h, bridge } = setup();
    expect(await run(h)).toEqual(['completed', 'cancelled']);
    const result = finish(h, bridge, { memoryLimitBytes: 1024 * MIB });
    expect(result.summary).toMatchObject({
      pass: true,
      declassified: true,
      complete: true,
      findings: [],
      failedRules: [],
      unavailableRules: [],
      // The doubles have no executor counters, and the worker writes no records.
      unsupported: ['isolation-snapshot-absent', 'worker-records-absent'],
      projections: { isolation: 'absent', supervisor: 'complete' },
      lostEvents: 0,
      unreadableEvents: 0,
      operationsTraced: 2,
      operationsCounted: 2,
      elapsedRecords: 2,
      memoryPeakMaxBytes: 8 * MIB,
    });
    expect(result.summary.residencyEvents).toBeGreaterThan(0);
    expect(result.json).not.toBeNull();
    expect(bridgeDisclosure(result, { numbers: RAW })).toBe(0);
    // Finish is idempotent and the recorder is released.
    expect(finish(h, bridge)).toBe(result);
    expect(bridge.recorder.stats().closed).toBe(true);
  });

  test('an unforwarded residency sink is named absent, never read as no residency work', async () => {
    const { h, bridge } = setup({ residency: false });
    await run(h);
    const { summary } = finish(h, bridge, { memoryLimitBytes: 1024 * MIB });
    expect(summary.residencyEvents).toBe(0);
    expect(summary.unsupported).toContain('residency-events-absent');
    // The residency owner counted steps that the trace lacks: missing evidence never passes.
    expect(summary).toMatchObject({ pass: false, findings: ['owner-count-mismatch'] });
  });

  test('without a verified limit containment is unchecked; a lower limit fails it', async () => {
    const plain = setup();
    await run(plain.h);
    expect(finish(plain.h, plain.bridge).summary.unsupported).toContain('memory-limit-unchecked');
    const low = setup();
    await run(low.h);
    const { summary } = finish(low.h, low.bridge, { memoryLimitBytes: 4 * MIB });
    expect(summary).toMatchObject({ pass: false, findings: ['memory-over-limit'] });
  });

  test('a launch without an outside memory reading leaves the peak unavailable', async () => {
    const { h, bridge } = setup();
    h.exec.scripts.push({ sampledMemoryBytes: null });
    const opening = h.supervisor.open(KEY);
    await h.advance(2_000);
    expect((await opening).ok).toBe(false);
    const { summary } = finish(h, bridge, { memoryLimitBytes: 1024 * MIB });
    expect(summary.unsupported).toContain('memory-peak-unavailable');
    expect(summary.memoryPeakMaxBytes).toBeNull();
  });

  test('an operation without its record has no elapsed time, and the counts must agree', () => {
    const bridge = createDiagnosticBridge({ maxWorkers: 2, clock: () => 1 });
    const events: SupervisorEvent[] = [
      { kind: 'worker-ready', atMs: 1, worker: 1 },
      {
        kind: 'operation-began',
        atMs: 1,
        worker: 1,
        op: 1,
        job: 0,
        command: 'checkpoint',
        attempt: 0,
        waitMs: 0,
      },
      // A missing operation record: no CPU, no sampled peak, and no elapsed time.
      {
        kind: 'operation-ended',
        atMs: 1,
        worker: 1,
        op: 1,
        job: 0,
        command: 'checkpoint',
        end: 'not-started',
        cpuMicros: null,
        elapsedMs: null,
        replyBytes: 0,
        peakMemoryBytes: null,
      },
    ];
    for (const e of events) bridge.onEvent(e);
    const { summary } = bridge.finish({
      counters: { supervisor: { operationEnds: { 'not-started': 2 } } },
      records: [],
    });
    expect(summary.unsupported).toContain('elapsed-unavailable');
    expect(summary).toMatchObject({
      operationsTraced: 1,
      operationsCounted: 2,
      elapsedRecords: 1,
      pass: false,
    });
  });

  test('unreadable owner counters refuse the projection without a throw', () => {
    const bridge = createDiagnosticBridge({ maxWorkers: 2, clock: () => 1 });
    const hostile = new Proxy(
      {},
      {
        get() {
          throw new Error(SECRET.text);
        },
        ownKeys() {
          throw new Error(SECRET.path);
        },
      }
    );
    const result = bridge.finish({ counters: hostile, records: hostile, isolation: hostile });
    expect(result.summary).toMatchObject({
      pass: false,
      projections: { isolation: 'refused', supervisor: 'refused' },
      operationsCounted: null,
    });
    expect(bridgeDisclosure(result, { strings: [SECRET.text, SECRET.path] })).toBe(0);
    expect(() => createDiagnosticBridge({ maxWorkers: 0 })).toThrow(TypeError);
  });
});

describe('the blocked reader control', () => {
  test('a stalled reader with room loses nothing and changes no result', async () => {
    const base = setup();
    const expected = await run(base.h);
    const { h, bridge } = setup({ blockedReader: true });
    expect(await run(h)).toEqual(expected);
    const { summary } = finish(h, bridge, { memoryLimitBytes: 1024 * MIB });
    expect(summary).toMatchObject({ pass: true, lostEvents: 0 });
    expect(summary.peakRetainedBytes).toBeLessThanOrEqual(DIAGNOSTIC_LIMITS.bytes);
  });

  test('a stalled reader past the cap drops records, never a result, a cancel or a reclaim', async () => {
    const base = setup();
    const expected = await run(base.h);
    const { h, bridge } = setup({ blockedReader: true, maxEvents: 6 });
    expect(await run(h)).toEqual(expected);
    const counters = h.supervisor.counters();
    const baseline = base.h.supervisor.counters();
    // The same cancel, the same retirements and the same reclaim as without the stall.
    expect(counters.supervisor.events.cancelsSent).toBe(baseline.supervisor.events.cancelsSent);
    expect(counters.supervisor.retires).toEqual(baseline.supervisor.retires);
    expect(counters.supervisor.events.reclaimConfirmed).toBe(
      baseline.supervisor.events.reclaimConfirmed
    );
    expect(counters.supervisor.events.observerFailures).toBe(0);
    const { summary } = finish(h, bridge, { memoryLimitBytes: 1024 * MIB });
    expect(summary.pass).toBe(false);
    expect(summary.complete).toBe(false);
    expect(summary.lostEvents).toBeGreaterThan(0);
    expect(summary.findings).toContain('events-lost');
  });
});

describe('an interrupted worker trace', () => {
  /**
   * Two workbooks: worker A starts a calculation and reports start and work, worker B completes an
   * edit. Then A is lost or its calculation is cancelled. Returns the bridge result.
   */
  async function twoWorkers(loss: boolean): Promise<BridgeResult> {
    let now = (): number => 0;
    const bridge = createDiagnosticBridge({ maxWorkers: 2, clock: () => now() });
    const began: Extract<SupervisorEvent, { kind: 'operation-began' }>[] = [];
    const h = harness(
      { compute: waitForAbort },
      {
        handoff: async () => ({ kind: 'handed-off' }) as const,
        onEvent: (e) => {
          if (e.kind === 'operation-began') began.push(e);
          bridge.onEvent(e);
        },
        onResidencyEvent: bridge.onResidencyEvent,
      }
    );
    now = () => h.clock.now();
    const key2 = { tenant: KEY.tenant + 1, workbook: KEY.workbook + 1, session: SECRET.jobs[1]! };
    for (const key of [KEY, key2]) {
      const opened = h.supervisor.open(key);
      await h.exec.flush();
      expect((await opened).ok).toBe(true);
    }
    const calc = recordingSink();
    const edit = recordingSink();
    h.supervisor.submit({ kind: 'compute', ...KEY, request: R1, revision: REV, sink: calc.sink });
    await h.advance(100);
    h.supervisor.submit({
      kind: 'echo',
      ...key2,
      request: R2,
      revision: REV,
      body: bytes(8, 3),
      sink: edit.sink,
    });
    await h.advance(20);
    expect(began).toHaveLength(2);
    const [a, b] = began as [(typeof began)[0], (typeof began)[0]];
    const send = (op: typeof a, kinds: number[]) => {
      for (const kind of kinds)
        expect(
          bridge.onWorkerRecord({
            worker: op.worker,
            operation: op.op,
            attempt: op.attempt,
            kind,
            tMicros: op.op * 100 + kind,
            value: kind === 2 ? 3 : 0,
          })
        ).toBe(true);
    };
    // A delivers its cancel end only when nothing interrupts it.
    send(a, loss ? [1, 2] : [1, 2, 5]);
    send(b, [1, 2, 3]);
    if (loss) (h.exec.workers[0] as FakeWorker).crash('worker-lost');
    else h.supervisor.cancel(KEY.session, R1);
    await h.advance(20);
    expect(calc.ended[0]?.cause).toBe(loss ? 'lost' : 'cancelled');
    expect(edit.ended[0]?.cause).toBe('completed');
    const closed = h.supervisor.close();
    await h.advance(200);
    await closed;
    return finish(h, bridge);
  }

  test('a lost worker that started an operation leaves the trace incomplete, never measured', async () => {
    const ordinary = await twoWorkers(false);
    expect(ordinary.summary).toMatchObject({ pass: true, complete: true, workerInterrupted: 0 });
    const lost = await twoWorkers(true);
    // Only the interruption: the loss itself is a valid end, and nothing else failed.
    expect(lost.summary).toMatchObject({
      pass: false,
      complete: false,
      findings: ['worker-interrupted'],
      failedRules: [],
      workerInterrupted: 1,
      workerElapsedMeasured: 1,
      workerElapsedUnavailable: 1,
    });
    expect((JSON.parse(lost.json!) as { complete: boolean }).complete).toBe(false);
    expect(lost.reconciliation.jobs.map((j) => [j.end, j.workerEvidence])).toEqual([
      ['lost', 'unavailable'],
      ['completed', 'measured'],
    ]);
  });
});
