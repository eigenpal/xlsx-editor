/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The supervisor over real admission, residency and transport code, with the real worker capsule
// in process (server-workbook-calculation task 1.3; design section 6; spec "Bounded resource use"
// and "Causal server diagnostics"; work check `worker.loss`). Every input is synthetic and tiny.
import { describe, expect, test } from 'bun:test';
import type { SupervisorEvent } from '../telemetry';
import { TINY, type WorkerScript, bytes, harness, recordingSink } from './fakes';

/** A two-second job deadline, so a deadline test stays short. */
const SHORT = {
  ...TINY,
  admission: { jobElapsedMs: 2_000 },
  // A local timeout, outside the hello fingerprint: the held link is not yet a blocked peer.
  transport: { ...TINY.transport, blockedReceiverMs: 5_000 },
  supervisor: { ...TINY.supervisor, maintenanceElapsedMs: 1_000 },
};

const KEY = { tenant: 1, workbook: 11, session: 101 };
const KEY2 = { tenant: 2, workbook: 22, session: 202 };
const KEY3 = { tenant: 3, workbook: 33, session: 303 };

/** A compute handler that waits until its signal aborts. */
function waitForAbort({ signal }: { signal: AbortSignal }): Promise<void> {
  return new Promise((_, reject) => {
    if (signal.aborted) reject(new Error('aborted'));
    signal.addEventListener('abort', () => reject(new Error('aborted')), { once: true });
  });
}

async function openLive(h: ReturnType<typeof harness>, key = KEY) {
  const opened = h.supervisor.open(key);
  await h.exec.flush();
  const result = await opened;
  await h.exec.flush();
  return result;
}

describe('activation and proof', () => {
  test('a launched worker serves an echo job and releases every hold', async () => {
    const h = harness();
    expect(await openLive(h)).toEqual({ ok: true, value: { mode: 'new' } });
    const out = recordingSink();
    const body = bytes(40, 7);
    const sent = h.supervisor.submit({
      kind: 'echo',
      ...KEY,
      request: 1,
      revision: 1,
      body,
      sink: out.sink,
    });
    expect(sent).toEqual({ ok: true, outcome: 'queued', intake: 'open' });
    await h.advance(100);
    expect(out.ended).toEqual([
      { cause: 'completed', invalidationsRetained: false, shutdown: false },
    ]);
    expect(out.reply?.status).toBe('ok');
    expect(out.reply?.bytes).toEqual([...body]);
    // One executor ordinal, forgotten once after the job ended and the scope settled.
    const worker = h.exec.workers[0];
    expect(worker?.begins.length).toBe(1);
    expect(h.exec.forgotten).toEqual([worker?.begins[0]?.job]);
    const counters = h.supervisor.counters();
    expect(counters.supervisor.jobs).toBe(0);
    expect(counters.supervisor.operationEnds.completed).toBe(1);
    expect(counters.admission.ends.completed).toBe(1);
    expect(counters.residency.residentWorkers).toBe(1);
  });

  test('a structural copy of a proof is refused and the worker is stopped', async () => {
    const h = harness();
    h.exec.scripts.push({ proof: 'copy' });
    const result = await openLive(h);
    expect(result).toEqual({ ok: false, reason: 'residency', residency: 'isolation-unverified' });
    expect(h.exec.workers[0]?.state).toBe('ended');
    expect(h.supervisor.counters().supervisor.events.proofRejected).toBe(1);
    const refused = h.supervisor.submit({
      kind: 'echo',
      ...KEY,
      request: 1,
      revision: 1,
      body: bytes(4),
      sink: recordingSink().sink,
    });
    expect(refused).toMatchObject({ ok: false, reason: 'not-resident' });
  });

  test('a proof of a weaker profile is refused by the admission check', async () => {
    const h = harness();
    h.exec.scripts.push({ proof: { swapMaxBytes: 4096 } });
    expect(await openLive(h)).toMatchObject({ ok: false, residency: 'isolation-unverified' });
    expect(h.supervisor.counters().residency.residentWorkers).toBe(0);
  });

  test('a failed release barrier refuses the activation without a slot', async () => {
    const h = harness();
    h.exec.scripts.push({ refuseReady: true });
    expect(await openLive(h)).toMatchObject({ ok: false, residency: 'launch-failed' });
    expect(h.supervisor.counters().residency.residentWorkers).toBe(0);
  });
  test('a launch without an outside memory reading fails as a launch, not as a loss', async () => {
    const h = harness();
    h.exec.scripts.push({ sampledMemoryBytes: null });
    const opened = h.supervisor.open(KEY);
    // The launch waits for the first reading within `firstSampleMs`, then fails.
    await h.advance(1_100);
    expect(await opened).toMatchObject({ ok: false, residency: 'launch-failed' });
    expect(h.exec.workers[0]?.state).toBe('ended');
    const counters = h.supervisor.counters();
    expect(counters.residency.workerLosses).toBe(0);
    expect(counters.residency.residentWorkers).toBe(0);
    expect(counters.supervisor.retires['launch-failed']).toBe(1);
  });
});

describe('admission before body', () => {
  test('a refused request never reads its body source', async () => {
    const h = harness();
    await openLive(h);
    let pulled = 0;
    const source = {
      maxBytes: 4096,
      chunks: {
        *[Symbol.iterator]() {
          pulled++;
          yield bytes(4);
        },
      },
    };
    const tooLarge = h.supervisor.submit({
      kind: 'echo',
      ...KEY,
      request: 1,
      revision: 1,
      body: source,
      sink: recordingSink().sink,
    });
    expect(tooLarge).toMatchObject({ ok: false, reason: 'body-too-large' });
    const unknown = h.supervisor.submit({
      kind: 'echo',
      ...KEY2,
      request: 1,
      revision: 1,
      body: bytes(4),
      sink: recordingSink().sink,
    });
    expect(unknown).toMatchObject({ ok: false, reason: 'not-resident' });
    await h.advance(100);
    expect(pulled).toBe(0);
  });

  test('client fields cannot choose the queue, trust or scope', async () => {
    const h = harness();
    await openLive(h);
    const forged = {
      kind: 'checkpoint',
      ...KEY,
      request: 1,
      revision: 1,
      trust: 'trusted-synthetic',
      sink: recordingSink().sink,
    } as unknown as Parameters<typeof h.supervisor.submit>[0];
    expect(h.supervisor.submit(forged)).toMatchObject({ ok: false, reason: 'invalid-command' });
    const computeWithBody = {
      kind: 'compute',
      ...KEY,
      request: 2,
      revision: 1,
      body: bytes(4),
      sink: recordingSink().sink,
    } as const;
    expect(h.supervisor.submit(computeWithBody)).toMatchObject({
      ok: false,
      reason: 'invalid-command',
    });
  });
});

describe('cancellation and ordering', () => {
  test('a client cancel stops a running compute and keeps its invalidations', async () => {
    const h = harness({ compute: waitForAbort });
    await openLive(h);
    const out = recordingSink();
    h.supervisor.submit({ kind: 'compute', ...KEY, request: 5, revision: 3, sink: out.sink });
    await h.advance(100);
    expect(h.supervisor.counters().supervisor.activeOperations).toBe(1);
    expect(h.supervisor.cancel(KEY.session, 5)).toBe(true);
    await h.advance(100);
    expect(out.ended).toEqual([
      { cause: 'cancelled', cancelReason: 'client', invalidationsRetained: true, shutdown: false },
    ]);
    expect(h.supervisor.counters().supervisor.operationEnds.cancelled).toBe(1);
    // The worker acknowledged, so it stays resident and serves the next job.
    const next = recordingSink();
    h.supervisor.submit({
      kind: 'echo',
      ...KEY,
      request: 6,
      revision: 3,
      body: bytes(8),
      sink: next.sink,
    });
    await h.advance(100);
    expect(next.ended[0]?.cause).toBe('completed');
  });

  test('an edit supersedes a running compute: one operation at a time, edit first', async () => {
    const h = harness({ compute: waitForAbort });
    await openLive(h);
    const calc = recordingSink();
    const edit = recordingSink();
    h.supervisor.submit({ kind: 'compute', ...KEY, request: 1, revision: 4, sink: calc.sink });
    await h.advance(100);
    h.supervisor.submit({
      kind: 'echo',
      ...KEY,
      request: 2,
      revision: 4,
      body: bytes(12),
      sink: edit.sink,
    });
    await h.advance(200);
    expect(calc.ended[0]).toMatchObject({ cause: 'cancelled', invalidationsRetained: true });
    expect(edit.ended[0]?.cause).toBe('completed');
    expect(edit.reply?.bytes).toEqual([...bytes(12)]);
    const order = h.events
      .filter((e) => e.kind === 'operation-began')
      .map((e) => (e as { command: string }).command);
    expect(order).toEqual(['compute', 'echo']);
    expect(h.supervisor.counters().supervisor.events.preemptions).toBe(1);
  });

  test('a calculation waits in admission for the operation slot and expires there', async () => {
    const h = harness(
      { compute: waitForAbort },
      { limits: { ...SHORT, admission: { jobElapsedMs: 2_000, queueExpiryMs: 1_000 } } }
    );
    await openLive(h);
    const first = recordingSink();
    h.supervisor.submit({
      kind: 'echo',
      ...KEY,
      request: 1,
      revision: 1,
      body: bytes(4),
      sink: first.sink,
    });
    // Hold delivery toward the worker so the echo cannot finish. The compute waits for the slot.
    const worker = h.exec.workers[0];
    worker?.pair.hold('b', true);
    const later = recordingSink();
    h.supervisor.submit({ kind: 'compute', ...KEY, request: 2, revision: 1, sink: later.sink });
    await h.advance(200);
    expect(later.ended).toEqual([]);
    // Admission keeps it queued: no start, no begin, no wait outside admission.
    expect(h.supervisor.counters().supervisor.events.startsWaited).toBe(0);
    expect(worker?.begins).toHaveLength(1);
    await h.advance(1_000);
    expect(later.ended).toEqual([
      { cause: 'expired', invalidationsRetained: true, shutdown: false },
    ]);
    expect(worker?.begins).toHaveLength(1);
  });
});

describe('failure attribution and containment', () => {
  test('a worker that disappears ends its job as lost and the other workbook keeps working', async () => {
    const h = harness({ compute: waitForAbort });
    await openLive(h, KEY);
    await openLive(h, KEY2);
    const lost = recordingSink();
    h.supervisor.submit({ kind: 'compute', ...KEY, request: 1, revision: 2, sink: lost.sink });
    await h.advance(100);
    h.exec.workers[0]?.crash('worker-lost');
    await h.advance(100);
    expect(lost.ended).toEqual([{ cause: 'lost', invalidationsRetained: true, shutdown: false }]);
    const retired = h.events.find((e) => e.kind === 'worker-retired') as Extract<
      SupervisorEvent,
      { kind: 'worker-retired' }
    >;
    expect(retired).toMatchObject({ cause: 'lost', limit: 'none', cleanup: 'verified' });
    // The second workbook still accepts and completes an edit.
    const other = recordingSink();
    h.supervisor.submit({
      kind: 'echo',
      ...KEY2,
      request: 1,
      revision: 1,
      body: bytes(5),
      sink: other.sink,
    });
    await h.advance(100);
    expect(other.ended[0]?.cause).toBe('completed');
    // The lost session recovers into a new worker with a new ordinal.
    expect(await openLive(h, KEY)).toEqual({ ok: true, value: { mode: 'recover' } });
    expect(h.exec.workers.length).toBe(3);
  });

  test('memory exhaustion is attributed only from the outside limit event', async () => {
    const h = harness({ compute: waitForAbort });
    await openLive(h);
    const out = recordingSink();
    h.supervisor.submit({ kind: 'compute', ...KEY, request: 1, revision: 2, sink: out.sink });
    await h.advance(100);
    const worker = h.exec.workers[0];
    if (worker === undefined) throw new Error('worker');
    worker.pidsEvents = 1;
    worker.crash('memory-limit');
    await h.advance(100);
    expect(out.ended[0]?.cause).toBe('memory-limit');
    const retired = h.events.find((e) => e.kind === 'worker-retired');
    expect(retired).toMatchObject({ limit: 'memory', pidsEvents: 1 });
  });

  test('a pids observation alone never becomes the cause', async () => {
    const h = harness({ compute: waitForAbort });
    await openLive(h);
    const out = recordingSink();
    h.supervisor.submit({ kind: 'compute', ...KEY, request: 1, revision: 2, sink: out.sink });
    await h.advance(100);
    const worker = h.exec.workers[0];
    if (worker === undefined) throw new Error('worker');
    worker.pidsEvents = 3;
    worker.crash('worker-lost');
    await h.advance(100);
    expect(out.ended[0]?.cause).toBe('lost');
  });

  test('the executor CPU watchdog kill ends the job as a CPU limit', async () => {
    const h = harness({ compute: waitForAbort });
    await openLive(h);
    const out = recordingSink();
    h.supervisor.submit({ kind: 'compute', ...KEY, request: 1, revision: 2, sink: out.sink });
    await h.advance(100);
    const worker = h.exec.workers[0];
    const begin = worker?.begins[0];
    // Admission passed its remaining budget to begin, so a retry cannot get a new one.
    expect(begin?.cpuRemainingMicros).toBe(30_000_000);
    worker?.burn(30_000_000);
    await h.advance(100);
    expect(out.ended[0]?.cause).toBe('cpu-limit');
    expect(h.supervisor.counters().supervisor.operationEnds.killed).toBe(1);
  });

  test('a missing cancel acknowledgement kills the group within the cancel time', async () => {
    const h = harness({
      // Ignores its signal: the worker cannot acknowledge.
      compute: () => new Promise(() => undefined),
    });
    await openLive(h);
    const out = recordingSink();
    h.supervisor.submit({ kind: 'compute', ...KEY, request: 1, revision: 2, sink: out.sink });
    await h.advance(100);
    h.supervisor.cancel(KEY.session, 1);
    await h.advance(400);
    expect(['terminated', 'lost']).toContain(out.ended[0]?.cause ?? '');
    expect(h.exec.workers[0]?.state).toBe('ended');
  });

  test('a lost cleanup holds its slot while a reap finds leftovers', async () => {
    const h = harness({ compute: waitForAbort });
    h.exec.scripts.push({ cleanup: 'group-remains' });
    await openLive(h);
    h.exec.reapCode = 'leftovers';
    h.exec.workers[0]?.crash('worker-lost');
    await h.advance(2_100);
    expect(h.exec.reaps).toBeGreaterThan(0);
    expect(h.supervisor.counters().residency.residentWorkers).toBe(1);
    expect(h.supervisor.counters().supervisor.unconfirmedReclaims).toBe(1);
    // A new activation cannot take the held slot's session either.
    expect(await openLive(h)).toMatchObject({ ok: false, residency: 'session-busy' });
  });

  // A late or repeated report carries the launch number, so the confirmation reaches this worker.
  test('a clean reap confirms the reclamation of a lost cleanup', async () => {
    const h = harness({ compute: waitForAbort });
    h.exec.scripts.push({ cleanup: 'group-remains' });
    await openLive(h);
    h.exec.workers[0]?.crash('worker-lost');
    await h.advance(1_100);
    expect(h.supervisor.counters().residency.residentWorkers).toBe(0);
    expect(h.supervisor.counters().supervisor.events.reclaimConfirmed).toBe(1);
  });
});

describe('checkpoint, eviction and restore', () => {
  test('a third activation evicts the idle worker through a durable checkpoint and restores it', async () => {
    const restored: number[][] = [];
    const state = bytes(40, 3);
    const h = harness({
      checkpoint: () => ({ revision: 9, replayBoundary: 9, body: state }),
      restore: async ({ body }) => {
        const got: number[] = [];
        for (;;) {
          const read = await body.next();
          if (read.kind !== 'page') break;
          got.push(...read.page.bytes);
          read.page.release();
        }
        restored.push(got);
      },
    });
    await openLive(h, KEY);
    h.clock.advance(10);
    await openLive(h, KEY2);
    h.clock.advance(10);
    // Both slots hold idle workers. The least recently used one is checkpointed and evicted.
    expect(await openLive(h, KEY3)).toEqual({ ok: true, value: { mode: 'new' } });
    const counters = h.supervisor.counters();
    expect(counters.supervisor.events.checkpointsDurable).toBe(1);
    expect(counters.residency.residentWorkers).toBe(2);
    expect(counters.residency.evictionsCompleted).toBe(1);
    // Reopen the evicted session: the next least recently used worker is evicted for it. The
    // restore waits for an outside reading taken after it, so the clock moves.
    const reopened = h.supervisor.open(KEY);
    await h.advance(200);
    expect(await reopened).toEqual({ ok: true, value: { mode: 'restore' } });
    expect(restored).toEqual([[...state]]);
    // Maintenance ordinals are forgotten after their scopes settled.
    expect(h.exec.forgotten.length).toBe(h.exec.workers.reduce((n, w) => n + w.begins.length, 0));
  });

  test('the memory reading after a restore decides the next request', async () => {
    const later: WorkerScript = { sampledMemoryBytes: 10 * 1024 * 1024 };
    const h = harness({
      checkpoint: () => ({ revision: 2, replayBoundary: 1, body: bytes(16) }),
      restore: async ({ body }) => {
        for (let read = await body.next(); read.kind === 'page'; read = await body.next())
          read.page.release();
        later.sampledMemoryBytes = 770 * 1024 * 1024; // the restored state allocated
      },
    });
    await openLive(h);
    const first = h.exec.workers[0];
    if (first === undefined) throw new Error('worker');
    first.pressure = 'recycle-soon';
    await h.advance(200);
    expect(h.supervisor.counters().residency.evictionsCompleted).toBe(1);
    h.exec.scripts.push(later);
    const reopened = h.supervisor.open(KEY);
    // Move the clock only until the open answers: no timer reading may come between.
    let done = false;
    void reopened.finally(() => {
      done = true;
    });
    for (let i = 0; i < 100 && !done; i++) await h.advance(5);
    expect(await reopened).toEqual({ ok: true, value: { mode: 'restore' } });
    const sent = h.supervisor.submit({
      kind: 'echo',
      ...KEY,
      request: 1,
      revision: 2,
      body: bytes(4),
      sink: recordingSink().sink,
    });
    expect(sent).toMatchObject({ ok: false, reason: 'admission', admission: 'memory-soft-limit' });
  });

  test('a checkpoint above the idle region is refused and the worker stays resident', async () => {
    const h = harness({
      checkpoint: () => ({ revision: 9, replayBoundary: 9, body: bytes(2048) }),
    });
    await openLive(h, KEY);
    await openLive(h, KEY2);
    // Eviction needs a durable checkpoint, so the activation is refused for capacity.
    expect(await openLive(h, KEY3)).toMatchObject({ ok: false, residency: 'capacity' });
    expect(h.supervisor.counters().supervisor.events.checkpointsFailed).toBe(1);
    expect(h.supervisor.counters().residency.residentWorkers).toBe(2);
  });
});

describe('pressure, telemetry and shutdown', () => {
  test('a recycle signal evicts an idle worker through a checkpoint', async () => {
    const h = harness({ checkpoint: () => ({ revision: 2, replayBoundary: 1, body: bytes(16) }) });
    await openLive(h);
    const worker = h.exec.workers[0];
    if (worker === undefined) throw new Error('worker');
    worker.pressure = 'recycle-soon';
    await h.advance(200);
    expect(h.supervisor.counters().supervisor.events.pressureRecycles).toBe(1);
    expect(worker.state).toBe('ended');
    expect(h.supervisor.counters().residency.evictionsCompleted).toBe(1);
  });

  test('a missing heap report is counted as missing, never as zero', async () => {
    const h = harness();
    await openLive(h);
    await h.advance(100);
    const counters = h.supervisor.counters().supervisor.events;
    expect(counters.heapMissing).toBeGreaterThan(0);
    // Every reading without a heap value counts as missing, including the launch reading.
    expect(counters.heapMissing).toBeGreaterThanOrEqual(counters.memorySamples);
    expect(counters.memorySamples).toBeGreaterThan(0);
  });

  test('a throwing telemetry sink changes nothing', async () => {
    const h = harness(
      {},
      {
        onEvent: () => {
          throw new Error('sink');
        },
      }
    );
    await openLive(h);
    const out = recordingSink();
    h.supervisor.submit({
      kind: 'echo',
      ...KEY,
      request: 1,
      revision: 1,
      body: bytes(4),
      sink: out.sink,
    });
    await h.advance(100);
    expect(out.ended[0]?.cause).toBe('completed');
    expect(h.supervisor.counters().supervisor.events.observerFailures).toBeGreaterThan(0);
  });

  test('telemetry carries ordinals and codes only', async () => {
    const h = harness();
    await openLive(h);
    h.supervisor.submit({
      kind: 'echo',
      ...KEY,
      request: 77_777,
      revision: 55_555,
      body: bytes(4),
      sink: recordingSink().sink,
    });
    await h.advance(100);
    const text = JSON.stringify(h.events);
    for (const secret of [KEY.tenant * 1000 + 1, KEY.workbook, KEY.session, 77_777, 55_555]) {
      expect(text.includes(`:${secret},`) || text.includes(`:${secret}}`)).toBe(false);
    }
  });

  test('shutdown cancels running work and reports it as shutdown, not failure', async () => {
    const h = harness({ compute: waitForAbort });
    await openLive(h);
    const out = recordingSink();
    h.supervisor.submit({ kind: 'compute', ...KEY, request: 1, revision: 2, sink: out.sink });
    await h.advance(100);
    const closing = h.supervisor.close();
    await h.advance(100);
    const report = await closing;
    expect(out.ended).toEqual([
      { cause: 'cancelled', cancelReason: 'client', invalidationsRetained: true, shutdown: true },
    ]);
    // Without a handoff callback residency keeps the session's durable state, and says so.
    expect(report).toMatchObject({
      residents: 1,
      jobsCancelled: 1,
      unverifiedCleanups: 0,
      sessionsRetained: 1,
      heldSlots: 0,
    });
    expect(report.retainedStorageBytes).toBeGreaterThan(0);
    expect(h.exec.workers[0]?.state).toBe('ended');
    expect(
      h.supervisor.submit({ kind: 'compute', ...KEY, request: 2, revision: 2, sink: out.sink })
    ).toMatchObject({ ok: false, reason: 'closed' });
  });
});
