// Worker meter records through the bridge, against supervisor operation events of the real
// event shape (task 8.1). Each case changes one record, so each finding names one cause.

import { describe, expect, test } from 'bun:test';

import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry.ts';
import { type WorkerMeterRecord, createDiagnosticBridge } from './bridge.ts';
import { METER_KINDS as K } from './worker-meter.ts';

/** One completed compute operation `op` of job `job` on worker `worker`, once it is ready. */
function operation(
  worker: number,
  op: number,
  job: number,
  end = 'completed',
  cause = end,
  attempt = 1
): SupervisorEvent[] {
  return [
    { kind: 'worker-ready', atMs: 0, worker },
    {
      kind: 'operation-began',
      atMs: 1,
      worker,
      op,
      job,
      command: 'compute',
      attempt,
      waitMs: 0,
    },
    {
      kind: 'operation-ended',
      atMs: 2,
      worker,
      op,
      job,
      command: 'compute',
      end: end as 'completed',
      cpuMicros: 10,
      elapsedMs: 1,
      replyBytes: 0,
      peakMemoryBytes: null,
    },
    {
      kind: 'job-ended',
      atMs: 2,
      job,
      cause: cause as 'completed',
      contributors: 1,
      shutdown: false,
    },
  ];
}

const rec = (
  operation: number,
  kind: number,
  tMicros: number,
  value = 0,
  worker?: number
): WorkerMeterRecord => ({
  operation,
  attempt: 1,
  kind,
  tMicros,
  value,
  ...(worker === undefined ? {} : { worker }),
});

/** The owner counters and job records that agree with `events`. */
function owner(events: SupervisorEvent[]) {
  const ends: Record<string, number> = {};
  const records: unknown[] = [];
  // The workers made ready, none retired yet: each is still resident.
  const ready = new Set<number>();
  for (const e of events)
    if (e.kind === 'worker-ready') ready.add(e.worker);
    else if (e.kind === 'operation-ended') ends[e.end] = (ends[e.end] ?? 0) + 1;
    else if (e.kind === 'job-ended')
      records.push({ job: e.job, attempt: 1, phase: 'calculating', cause: e.cause });
  const counters = {
    supervisor: {
      events: {
        jobsEnded: records.length,
        preemptions: 0,
        observerFailures: 0,
        launches: ready.size,
        launchRefused: 0,
        // No writer runs here: each writer counter is a measured zero.
        opens: 0,
        checkpointsDurable: 0,
        checkpointsFailed: 0,
        writeAttempts: 0,
        writesStopped: 0,
        deliveriesEnded: 0,
        deliveredCopies: 0,
        replayedCommands: 0,
        journalAppends: 0,
        writesAccepted: 0,
        writesNoOp: 0,
        writesDuplicate: 0,
        writesRefused: 0,
        saves: 0,
        savesSaved: 0,
        replays: 0,
      },
      retires: {},
      operationEnds: ends,
      residents: ready.size,
    },
    residency: {
      launches: 0,
      evictionsStarted: 0,
      workerLosses: 0,
      workerDiscards: 0,
      savesQueued: 0,
      savesGranted: 0,
      diagnosticEvents: 0,
      diagnosticFailures: 0,
      refusals: {},
    },
  };
  return { counters, records };
}

function run(events: SupervisorEvent[], records: WorkerMeterRecord[]) {
  let t = 0;
  const bridge = createDiagnosticBridge({ maxWorkers: 2, clock: () => ++t });
  for (const e of events) bridge.onEvent(e);
  for (const r of records) bridge.onWorkerRecord(r);
  const result = bridge.finish(owner(events));
  return { result, codes: result.reconciliation.findings.map((f) => f.code) };
}

const complete = [rec(5, K.start, 1_000), rec(5, K.work, 1_400, 7), rec(5, K.complete, 3_000)];

describe('worker operations joined to supervisor operations', () => {
  test('a matching operation is measured on the worker clock, with its work', () => {
    const { result, codes } = run(operation(1, 5, 9), complete);
    expect(codes).toEqual([]);
    expect(result.reconciliation.totals).toMatchObject({
      workerOperations: 1,
      workerElapsedMeasured: 1,
      workerElapsedUnavailable: 0,
      workerElapsedMaxMs: 2,
      workerWorkUnits: 7,
    });
    expect(result.summary.unsupported).not.toContain('worker-records-absent');
    expect(result.reconciliation.jobs[0]?.workerEvidence).toBe('measured');
  });

  test('an end at the start time is a measured zero, not unavailable', () => {
    const { result } = run(operation(1, 5, 9), [rec(5, K.start, 1_000), rec(5, K.complete, 1_000)]);
    expect(result.reconciliation.totals).toMatchObject({
      workerElapsedMeasured: 1,
      workerElapsedUnavailable: 0,
      workerElapsedMaxMs: 0,
    });
  });

  test('a missing end is a finding, and its elapsed time is unavailable', () => {
    const { result, codes } = run(operation(1, 5, 9), complete.slice(0, 2));
    expect(codes).toEqual(['worker-end-missing']);
    expect(result.reconciliation.totals).toMatchObject({
      workerElapsedMeasured: 0,
      workerElapsedUnavailable: 1,
      workerElapsedMaxMs: null,
    });
    expect(result.summary.pass).toBe(false);
  });

  test('an end that contradicts the supervisor is a mismatch', () => {
    for (const [end, kind] of [
      ['failed', K.complete],
      ['cancelled', K.fail],
      ['completed', K.cancel],
    ] as const) {
      const { codes, result } = run(operation(1, 5, 9, end), [
        rec(5, K.start, 1_000),
        rec(5, kind, 3_000),
      ]);
      expect(codes).toEqual(['worker-end-mismatch']);
      expect(result.reconciliation.jobs[0]?.workerEvidence).toBe('unavailable');
    }
  });

  test('a record of an operation that the supervisor never began is unknown', () => {
    const { codes } = run(operation(1, 5, 9), [...complete, rec(77, K.start, 4_000)]);
    expect(codes).toEqual(['worker-op-unknown']);
  });

  test('work before its start, or a record after its end, is out of order', () => {
    expect(run(operation(1, 5, 9), [rec(5, K.work, 500, 1), ...complete]).codes).toEqual([
      'worker-op-order',
    ]);
    expect(run(operation(1, 5, 9), [...complete, rec(5, K.work, 3_500, 1)]).codes).toEqual([
      'worker-op-order',
    ]);
  });

  test('a dropped worker record makes the evidence incomplete and the time unavailable', () => {
    const { result, codes } = run(operation(1, 5, 9), [...complete, rec(5, K.dropped, 3_000, 2)]);
    expect(codes).toEqual(['worker-records-dropped']);
    expect(result.summary).toMatchObject({ pass: false, workerDropped: 2 });
    expect(result.reconciliation.totals.workerElapsedUnavailable).toBe(1);
  });

  test('a killed or lost operation that its worker started is an interrupted trace', () => {
    for (const end of ['killed', 'worker-lost']) {
      const { result, codes } = run(operation(1, 5, 9, end, 'lost'), complete.slice(0, 2));
      // The loss is a valid end with no other finding, so a harness can name it as expected.
      expect(codes).toEqual(['worker-interrupted']);
      expect(result.reconciliation.jobs[0]).toMatchObject({
        end: 'lost',
        workerEvidence: 'unavailable',
      });
      expect(result.summary).toMatchObject({
        pass: false,
        complete: false,
        workerInterrupted: 1,
        workerElapsedMeasured: 0,
        workerElapsedUnavailable: 1,
      });
      expect((JSON.parse(result.json!) as { complete: boolean }).complete).toBe(false);
    }
  });

  test('a worker end delivered before the loss is measured, with no interruption', () => {
    const { result, codes } = run(operation(1, 5, 9, 'worker-lost', 'lost'), complete);
    expect(codes).toEqual([]);
    expect(result.summary).toMatchObject({ workerInterrupted: 0, workerElapsedMeasured: 1 });
  });

  test('a worker start of an operation that never started contradicts the supervisor', () => {
    for (const records of [[], complete.slice(0, 1), complete]) {
      const { result, codes } = run(operation(1, 5, 9, 'not-started', 'cancelled'), records);
      expect(codes).toEqual(['worker-end-mismatch']);
      expect(result.summary.pass).toBe(false);
      expect(result.reconciliation.jobs[0]?.workerEvidence).toBe('unavailable');
    }
  });

  test('an orderly end without its worker end leaves the job evidence unavailable', () => {
    const { result, codes } = run(operation(1, 5, 9), complete.slice(0, 2));
    expect(codes).toEqual(['worker-end-missing']);
    expect(result.reconciliation.jobs[0]?.workerEvidence).toBe('unavailable');
    expect(result.summary.workerInterrupted).toBe(0);
  });
});

describe('worker clocks', () => {
  test('two workers keep independent clocks: no cross-worker order is assumed', () => {
    const events = [...operation(1, 5, 9), ...operation(2, 6, 10)];
    // Worker 2's clock reads far below worker 1's: another process, another origin.
    const records = [
      rec(5, K.start, 9_000_000, 0, 1),
      rec(5, K.complete, 9_000_500, 0, 1),
      rec(6, K.start, 10, 0, 2),
      rec(6, K.complete, 20, 0, 2),
    ];
    const { result, codes } = run(events, records);
    expect(codes).toEqual([]);
    expect(result.summary.lostEvents + result.reconciliation.totals.lostEvents).toBe(0);
    expect(result.reconciliation.totals.workerElapsedMeasured).toBe(2);
  });

  test('one worker clock that goes back is unavailable, never clamped', () => {
    const records = [rec(5, K.start, 2_000, 0, 1), rec(5, K.complete, 1_000, 0, 1)];
    const { result, codes } = run(operation(1, 5, 9), records);
    expect(codes).toContain('clock-regression');
    expect(result.reconciliation.totals.workerElapsedUnavailable).toBe(1);
  });

  test('a malformed record or image is refused and counted, never thrown', () => {
    let t = 0;
    const bridge = createDiagnosticBridge({ maxWorkers: 2, clock: () => ++t });
    expect(bridge.onWorkerRecord({ operation: 1, attempt: 1, kind: 9, tMicros: 1, value: 0 })).toBe(
      false
    );
    expect(
      bridge.onWorkerRecord({ operation: 1, attempt: 1, kind: 1, tMicros: -1, value: 0 })
    ).toBe(false);
    expect(bridge.onWorkerRecord(null as never)).toBe(false);
    expect(bridge.ingestWorkerImage(new Uint8Array(7))).toBe(false);
    const { summary, reconciliation } = bridge.finish({ counters: {}, records: [] });
    expect(summary).toMatchObject({ workerRefused: 3, workerImagesRefused: 1, pass: false });
    expect(reconciliation.findings.map((f) => f.code)).toEqual(
      expect.arrayContaining(['worker-image-refused', 'records-refused'])
    );
  });
});

describe('one field rule and bounded sums', () => {
  test('a single record follows the image rule: a value only on work, at least 1 on dropped', () => {
    let t = 0;
    const bridge = createDiagnosticBridge({ maxWorkers: 2, clock: () => ++t });
    for (const kind of [K.start, K.complete, K.refused, K.cancel, K.fail])
      expect(bridge.onWorkerRecord(rec(1, kind, 800, 903, 3))).toBe(false);
    expect(bridge.onWorkerRecord(rec(1, K.dropped, 800, 0, 3))).toBe(false);
    expect(bridge.onWorkerRecord({ ...rec(1, K.start, 800), operation: 0 })).toBe(false);
    expect(bridge.onWorkerRecord({ ...rec(1, K.start, 800), attempt: 1.5 })).toBe(false);
    expect(bridge.onWorkerRecord(rec(1, K.start, 800, 0, 0))).toBe(false);
    expect(bridge.onWorkerRecord(rec(1, K.start, 800, 0, 3))).toBe(true);
    expect(bridge.onWorkerRecord(rec(1, K.work, 900, 903, 3))).toBe(true);
    expect(bridge.finish({ counters: {}, records: [] }).summary.workerRefused).toBe(9);
  });

  for (const kind of [K.work, K.dropped])
    test(`two safe counts whose sum is not safe saturate as a finding (kind ${kind})`, () => {
      const events = operation(1, 5, 9);
      let t = 0;
      const bridge = createDiagnosticBridge({ maxWorkers: 2, clock: () => ++t });
      for (const e of events) bridge.onEvent(e);
      for (const r of [
        rec(5, K.start, 800),
        rec(5, kind, 800, Number.MAX_SAFE_INTEGER),
        rec(5, kind, 800, 1),
      ])
        expect(bridge.onWorkerRecord(r)).toBe(true);
      const { summary, reconciliation } = bridge.finish(owner(events));
      expect(summary.pass).toBe(false);
      expect(summary.complete).toBe(false);
      expect(reconciliation.findings.map((f) => f.code)).toContain('count-overflow');
      if (kind === K.work) expect(summary.workerWorkUnits).toBe(Number.MAX_SAFE_INTEGER);
      else expect(summary.workerDropped).toBe(Number.MAX_SAFE_INTEGER);
    });
});

describe('joins and owner counts', () => {
  test('a worker record names the attempt and worker of its operation', () => {
    expect(run(operation(1, 5, 9), complete).codes).toEqual([]);
    const otherAttempt = complete.map((r, i) => (i === 1 ? { ...r, attempt: 2 } : r));
    expect(run(operation(1, 5, 9), otherAttempt).codes).toEqual(['worker-op-mismatch']);
    const otherWorker = complete.map((r) => ({ ...r, worker: 2 }));
    expect(run(operation(1, 5, 9), otherWorker).codes).toEqual(['worker-op-mismatch']);
    const sameWorker = complete.map((r) => ({ ...r, worker: 1 }));
    expect(run(operation(1, 5, 9), sameWorker).codes).toEqual([]);
  });

  test('an operation ends on the worker that began it', () => {
    const events = operation(1, 5, 9).map((e) =>
      e.kind === 'operation-ended' ? { ...e, worker: 2 } : e
    );
    expect(run(events, complete).codes).toEqual(['operation-worker-mismatch']);
  });

  test('a job operation on a worker without a ready record is a finding', () => {
    const events = operation(1, 5, 9).filter((e) => e.kind !== 'worker-ready');
    expect(run(events, complete).codes).toEqual(['worker-unready']);
  });

  test('a record that an owner counted and the trace lacks is a finding', () => {
    const events = operation(1, 5, 9);
    const evidence = owner(events);
    const finish = (counters: object) => {
      let t = 0;
      const bridge = createDiagnosticBridge({ maxWorkers: 2, clock: () => ++t });
      for (const e of events) bridge.onEvent(e);
      for (const r of complete) bridge.onWorkerRecord(r);
      const { summary } = bridge.finish({ counters, records: evidence.records });
      return summary;
    };
    const c = evidence.counters;
    expect(finish(c).findings).toEqual([]);
    for (const changed of [
      { ...c, supervisor: { ...c.supervisor, retires: { close: 1 } } },
      { ...c, supervisor: { ...c.supervisor, events: { ...c.supervisor.events, jobsEnded: 2 } } },
      { ...c, residency: { ...c.residency, launches: 1 } },
      { ...c, residency: { ...c.residency, diagnosticFailures: 1 } },
    ])
      expect(finish(changed)).toMatchObject({ pass: false, findings: ['owner-count-mismatch'] });
    // A refusal that the event gate never delivers is not a missing record.
    const reentrant = { ...c, residency: { ...c.residency, refusals: { reentrant: 2 } } };
    expect(finish(reentrant).findings).toEqual([]);
  });
});

describe('retry links of owner records', () => {
  /**
   * Job 9 is cancelled by its client, then job 10 runs the same input. `attempts` are the attempt
   * numbers of the two jobs; `links` are the `retryOf` of each record.
   */
  function retry(attempts: [number, number], links: [number?, number?]): string[] {
    const events = [
      ...operation(1, 5, 9, 'cancelled', 'cancelled', attempts[0]),
      ...operation(1, 6, 10, 'completed', 'completed', attempts[1]),
    ];
    const { counters, records } = owner(events);
    const linked = records.map((r, i) => ({
      ...(r as object),
      attempt: attempts[i],
      ...(links[i] === undefined ? {} : { retryOf: links[i] }),
    }));
    let t = 0;
    const bridge = createDiagnosticBridge({ maxWorkers: 2, clock: () => ++t });
    for (const e of events) bridge.onEvent(e);
    return bridge.finish({ counters, records: linked }).reconciliation.findings.map((f) => f.code);
  }

  test('each retry uses the attempt from its own operation', () => {
    // Admission returns the attempt of a client cancel, so the retry has the same number.
    expect(retry([1, 1], [undefined, 9])).toEqual([]);
    expect(retry([2, 2], [undefined, 9])).toEqual([]);
    expect(retry([1, 2], [undefined, 9])).toEqual([]);
    // A replacement or a reset can produce a lower attempt, even on an earlier request.
    expect(retry([2, 1], [undefined, 9])).toEqual([]);
  });

  test('a retry names a job that ended before its own first record', () => {
    expect(retry([1, 1], [10, undefined])).toEqual(['owner-record-mismatch']);
    expect(retry([1, 1], [undefined, 10])).toEqual(['owner-record-mismatch']);
    expect(retry([1, 1], [undefined, 77])).toEqual(['owner-record-mismatch']);
  });
});
