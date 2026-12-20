// The interrupted trace exception over real reconciler output (server-workbook-calculation task
// 1.4; diagnostics.md, "Explain invalidation and memory"). The real supervisor with its in-process
// worker doubles, the real 8.1 bridge and reconciliation, a manual clock and tiny synthetic
// inputs: no process, no container. Worker A starts a calculation and reports start and work;
// worker B completes an edit; then A ends by `crash`. `describeInterruption` must give a record
// that the case check accepts only for a proven cause of its own case.
import { describe, expect, test } from 'bun:test';
import {
  type FakeWorker,
  bytes,
  harness,
  recordingSink,
} from '../../packages/server/src/supervisor/__tests__/fakes';
import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry';
import { type BridgeResult, createDiagnosticBridge } from '../server-diagnostics/bridge';
import { checkEvidence } from './evidence';
import { describeInterruption, interruptionGap, summaryComplete } from './case-check';
import { context, passingParts, validEvidence } from './fixtures';

type Rec = Record<string, unknown>;

/**
 * The doubles below measure one worker operation besides the interrupted one. The checks of the
 * cases need more (`minMeasuredOps`), so these calls give the minimum of this run, `ONE`; the
 * full evidence check below shows that the case minimum still refuses this short run.
 */
const ONE = 1;

/** The passing outside and supervisor parts of a case, with the end cause `endCause`. */
function parts(id: keyof ReturnType<typeof passingParts>, endCause: string) {
  const p = passingParts()[id];
  return { external: p.external, supervisor: { ...p.supervisor, endCause } };
}
const KEY = Object.freeze({ tenant: 11, workbook: 12, session: 13 });
const KEY2 = Object.freeze({ tenant: 21, workbook: 22, session: 23 });

function waitForAbort({ signal }: { signal: AbortSignal }): Promise<void> {
  return new Promise((_, reject) => {
    if (signal.aborted) reject(new Error('aborted'));
    signal.addEventListener('abort', () => reject(new Error('aborted')), { once: true });
  });
}

/** `end`: how worker A's calculation ends. `null` cancels it in order. */
async function twoWorkers(
  end: 'worker-lost' | 'memory-limit' | null,
  sendEnd = false
): Promise<{ result: BridgeResult; cause: string | undefined }> {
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
  for (const key of [KEY, KEY2]) {
    const opened = h.supervisor.open(key);
    await h.exec.flush();
    expect((await opened).ok).toBe(true);
  }
  const calc = recordingSink();
  const edit = recordingSink();
  h.supervisor.submit({ kind: 'compute', ...KEY, request: 31, revision: 41, sink: calc.sink });
  await h.advance(100);
  h.supervisor.submit({
    kind: 'echo',
    ...KEY2,
    request: 32,
    revision: 41,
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
  send(a, end === null || sendEnd ? [1, 2, 5] : [1, 2]);
  send(b, [1, 2, 3]);
  if (end !== null) (h.exec.workers[0] as FakeWorker).crash(end);
  else h.supervisor.cancel(KEY.session, 31);
  await h.advance(20);
  expect(edit.ended[0]?.cause).toBe('completed');
  const closed = h.supervisor.close();
  await h.advance(200);
  await closed;
  const result = bridge.finish({
    counters: h.supervisor.counters(),
    records: h.supervisor.records(),
    memoryLimitBytes: 1024 * 1024 * 1024,
  });
  return { result, cause: calc.ended[0]?.cause };
}

/**
 * The supervisor doubles give no isolation snapshot, so a real summary names
 * `isolation-snapshot-absent` and an absent isolation projection. The strict check refuses that
 * (see the first control). The positive paths replace only those two fields with what a live
 * executor snapshot gives; every other field is the real reconciler output.
 */
function withIsolation(result: BridgeResult): BridgeResult['summary'] {
  const s = result.summary;
  expect(s.unsupported).toEqual(['isolation-snapshot-absent']);
  expect(s.projections.isolation).toBe('absent');
  return { ...s, unsupported: [], projections: { ...s.projections, isolation: 'complete' } };
}

describe('an interrupted trace from the real reconciler', () => {
  test('an orderly cancel is complete and has no interruption record', async () => {
    const { result } = await twoWorkers(null);
    expect(describeInterruption(result)).toBeNull();
    expect(result.summary.workerInterrupted).toBe(0);
    expect(summaryComplete(withIsolation(result), false)).toBe(true);
    // Without the isolation projection, the same trace is not complete.
    expect(summaryComplete(result.summary, false)).toBe(false);
  });

  test('a memory limit exit proven from outside is accepted as interrupted, never as complete', async () => {
    const { result, cause } = await twoWorkers('memory-limit');
    expect(cause).toBe('memory-limit');
    const record = describeInterruption(result);
    expect(record).toEqual({
      schema: 'server-limits-interruption/1',
      state: 'interrupted',
      findings: 1,
      moreFindings: 0,
      workerInterrupted: 1,
      jobs: 1,
      moreJobs: 0,
      end: 'memory-limit',
      provenExit: 'memory-limit',
    });
    expect(result.summary).toMatchObject({ pass: false, complete: false });
    // Missing isolation evidence is never covered by the exception.
    expect(
      interruptionGap('memory', result.summary, record, parts('memory', 'memory-limit'), ONE)
    ).toBe('summary');
    const summary = withIsolation(result);
    expect(summaryComplete(summary, true)).toBe(false);
    expect(
      interruptionGap('memory', summary, record, parts('memory', 'memory-limit'), ONE)
    ).toBeNull();
    // The same trace in the wrong case, or bound to another end cause.
    expect(interruptionGap('cpu', summary, record, parts('cpu', 'memory-limit'), ONE)).toBe(
      'interruption.end'
    );
    expect(
      interruptionGap('cancel-ack', summary, record, parts('cancel-ack', 'memory-limit'), ONE)
    ).toBe('case');
    expect(
      interruptionGap('cancel-timeout', summary, record, parts('cancel-timeout', 'terminated'), ONE)
    ).toBe('interruption.end');
    expect(interruptionGap('memory', summary, record, parts('memory', 'lost'), ONE)).toBe(
      'interruption.end'
    );
    // The memory case measures at least four operations: this short run is refused there.
    expect(interruptionGap('memory', summary, record, parts('memory', 'memory-limit'), 4)).toBe(
      'summary'
    );
    for (const id of ['memory', 'cpu'] as const) {
      const e = validEvidence();
      const row = (e.cases as Rec[]).find((c) => c.id === id) as Rec;
      row.diagnostics = summary;
      row.interruption = record;
      const checked = checkEvidence(e, context());
      const verdict = checked.cases.find((c) => c.id === id);
      expect([id, verdict?.diagnostics, verdict?.pass]).toEqual([id, 'gap', false]);
      // Both cases need more measured operations than this run has.
      expect(checked.gaps).toContainEqual({
        code: 'diagnostics-incomplete',
        case: id,
        field: 'summary',
      });
    }
  });

  test('a lost worker with no proven cause is never accepted', async () => {
    const { result, cause } = await twoWorkers('worker-lost');
    expect(cause).toBe('lost');
    const record = describeInterruption(result);
    expect(record).toMatchObject({ findings: 1, workerInterrupted: 1, jobs: 1, end: 'lost' });
    expect(record?.provenExit).toBe('worker-lost');
    const summary = withIsolation(result);
    // The cancel-timeout case accepts the end `lost`, but only with the outside exit it names.
    expect(
      interruptionGap('cancel-timeout', summary, record, parts('cancel-timeout', 'lost'), ONE)
    ).toBe('interruption.provenExit');
    expect(interruptionGap('memory', summary, record, parts('memory', 'memory-limit'), ONE)).toBe(
      'interruption.end'
    );
  });

  test('a worker that delivered its end before the kill leaves a complete trace', async () => {
    // The 8.1 reconciler does not compare a worker end with a killed operation end: the worker
    // may end in order and then be killed. The trace is then complete, with no interruption
    // record, and the memory case still needs its outside proof.
    const { result, cause } = await twoWorkers('memory-limit', true);
    expect(cause).toBe('memory-limit');
    expect(describeInterruption(result)).toBeNull();
    expect(result.summary).toMatchObject({ pass: true, complete: true, workerInterrupted: 0 });
    expect(summaryComplete(withIsolation(result), true)).toBe(true);
  });
});
