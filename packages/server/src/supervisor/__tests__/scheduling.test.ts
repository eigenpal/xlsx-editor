/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Scheduling scenarios from the supervisor review: admission keeps work queued until the one
// operation slot is free, a client callback cannot hold an executor entry, a cancelled or lost
// operation reports no result, and charges use the executor's conservative values.
import { describe, expect, test } from 'bun:test';
import { resolveSupervisorLimits } from '../limits';
import { TINY, bytes, harness, recordingSink } from './fakes';
import { A, B, C, activate, calc, edit, hold, wait } from './scenarios';

const SMALL = {
  ...TINY,
  admission: { jobElapsedMs: 500, jobCpuMicros: 5000, queueExpiryMs: 150 },
  supervisor: { ...TINY.supervisor, maintenanceElapsedMs: 400, maintenanceCpuMicros: 4000 },
};

describe('one operation slot per worker', () => {
  test('control, edits drain in order with pause and resume', async () => {
    const resumes: number[] = [];
    const h = harness({}, { onIntakeOpen: (id) => resumes.push(id) });
    await activate(h);
    const changes = Array.from({ length: 9 }, (_, i) => edit(h, i + 1));
    expect(changes[5].sent).toMatchObject({ ok: true, intake: 'paused' });
    expect(changes[7].sent.ok).toBe(true);
    expect(changes[8].sent).toMatchObject({ ok: false, admission: 'edit-batches' });
    await h.exec.flush();
    const order = h.events.filter((e) => e.kind === 'operation-began').map((e) => e.job);
    expect(order).toEqual([1, 2, 3, 4, 5, 6, 7, 8]);
    expect(resumes).toEqual([A.session]);
    expect(h.exec.forgotten).toEqual([1, 2, 3, 4, 5, 6, 7, 8]);
    for (const change of changes.slice(0, 8)) {
      expect(change.out.ended).toHaveLength(1);
      expect(change.out.ended[0].cause).toBe('completed');
      expect(change.out.reply?.bytes).toEqual([...change.data]);
    }
  });
  test('control, preemption charges consumed CPU and preserves attempt', async () => {
    const h = harness({ compute: wait }, { limits: SMALL });
    await activate(h);
    const first = calc(h, 1);
    await h.exec.flush();
    const w = h.exec.workers[0];
    w.burn(301);
    const second = edit(h, 2);
    await h.exec.flush();
    expect(h.supervisor.records()[0]).toMatchObject({
      cause: 'cancelled',
      cancelReason: 'preempted',
      cpuJobMicros: 301,
    });
    expect(first.out.ended[0].invalidationsRetained).toBe(true);
    expect(second.out.ended[0].cause).toBe('completed');
    const retry = calc(h, 1);
    expect(retry.sent).toMatchObject({ ok: true });
    await h.exec.flush();
    expect(w.begins[2]).toMatchObject({ attempt: 1, cpuRemainingMicros: 4699 });
    h.supervisor.cancel(A.session, 1);
    await h.exec.flush();
  });
  test('queued edit outranks a waiting calculation before the next executor begin', async () => {
    const h = harness({ compute: wait });
    await activate(h);
    edit(h, 1);
    edit(h, 2);
    calc(h, 3);
    await h.exec.flush();
    const order = h.events.filter((e) => e.kind === 'operation-began').map((e) => e.command);
    h.supervisor.cancel(A.session, 3);
    await h.exec.flush();
    expect(order.slice(0, 2)).toEqual(['echo', 'echo']);
  });
  test('calculation queue expiry includes wait for writer', async () => {
    const h = harness({ compute: wait }, { limits: SMALL });
    await activate(h);
    const w = h.exec.workers[0];
    w.pair.hold('b', true);
    edit(h, 1);
    const later = calc(h, 2);
    await h.advance(200);
    const early = [...later.out.ended];
    w.pair.hold('b', false);
    await h.exec.flush();
    h.supervisor.cancel(A.session, 2);
    await h.exec.flush();
    expect(early[0]).toMatchObject({ cause: 'expired', invalidationsRetained: true });
    expect(w.begins.length).toBe(1);
  });
  test('a waiting operation does not begin after memory pressure', async () => {
    const h = harness({ compute: wait }, { limits: SMALL });
    const script = { sampledMemoryBytes: 1_048_576 };
    h.exec.scripts.push(script);
    await activate(h);
    const w = h.exec.workers[0];
    w.pair.hold('b', true);
    edit(h, 1);
    calc(h, 2);
    script.sampledMemoryBytes = 768 * 1024 * 1024;
    await h.advance(100);
    const refused = edit(h, 3).sent;
    expect(refused).toMatchObject({ ok: false, admission: 'memory-soft-limit' });
    w.pair.hold('b', false);
    await h.exec.flush();
    h.supervisor.cancel(A.session, 2);
    await h.exec.flush();
    expect(w.begins.length).toBe(1);
  });
  test('CPU exhaustion belongs to the active operation only', async () => {
    const h = harness({ compute: wait }, { limits: SMALL });
    await activate(h);
    const w = h.exec.workers[0];
    w.pair.hold('b', true);
    const first = edit(h, 1);
    const later = calc(h, 2);
    await h.exec.flush();
    expect(w.begins.length).toBe(1);
    w.burn(5000);
    await h.exec.flush();
    const records = h.supervisor.records();
    await activate(h);
    const retry = calc(h, 2);
    expect(first.out.ended[0].cause).toBe('cpu-limit');
    expect(later.out.ended[0].cause).toBe('lost');
    expect(records[1].cpuJobMicros).toBe(0);
    expect(retry.sent.ok).toBe(true);
  });
  test('expiry of queued edit and retry do not revive the old sink', async () => {
    const h = harness({}, { limits: SMALL });
    await activate(h);
    const w = h.exec.workers[0];
    w.pair.hold('b', true);
    const first = edit(h, 1);
    const pending = edit(h, 2);
    await h.advance(200);
    expect(pending.out.ended[0]?.cause).toBe('expired');
    const retry = edit(h, 2);
    expect(retry.sent.ok).toBe(true);
    w.pair.hold('b', false);
    await h.exec.flush();
    expect(first.out.ended[0]?.cause).toBe('completed');
    expect(pending.out.ended).toHaveLength(1);
    expect(retry.out.ended[0]?.cause).toBe('completed');
    expect(h.supervisor.counters().supervisor.jobs).toBe(0);
  });
  test('loss retracts paused intake before notifying the caller', async () => {
    const resumes: number[] = [];
    const h = harness({}, { onIntakeOpen: (id) => resumes.push(id) });
    await activate(h);
    const w = h.exec.workers[0];
    w.pair.hold('b', true);
    const changes = Array.from({ length: 6 }, (_, i) => edit(h, i + 1));
    expect(changes[5].sent).toMatchObject({ ok: true, intake: 'paused' });
    w.crash();
    await h.exec.flush();
    expect(resumes).toEqual([]);
  });
});

describe('terminal cleanup and stale replies', () => {
  test('a pending sink cannot keep a settled operation charged after timed cancellation', async () => {
    const h = harness({}, { limits: SMALL });
    await activate(h);
    const w = h.exec.workers[0];
    const asyncConsumer = hold<void>();
    let called = 0;
    const sink = recordingSink();
    sink.sink.reply = async (reply) => {
      called++;
      reply.body.discard();
      await asyncConsumer.p;
    };
    const change = edit(h, 1, 1, A, sink);
    await h.exec.flush();
    expect(called).toBe(1);
    const before = w.state;
    await h.advance(900);
    const observed = {
      before,
      after: w.state,
      ended: change.out.ended,
      forgotten: [...h.exec.forgotten],
      jobs: h.supervisor.counters().supervisor.jobs,
      operationsEnded: h.events.filter((e) => e.kind === 'operation-ended').length,
    };
    asyncConsumer.resolve();
    await h.exec.flush();
    expect(observed.forgotten).toEqual([1]);
    expect(observed.operationsEnded).toBe(1);
  });
  test('a sink held during worker loss does not block terminal cleanup', async () => {
    const h = harness();
    await activate(h);
    const w = h.exec.workers[0];
    const asyncConsumer = hold<void>();
    let held: any;
    const sink = recordingSink();
    sink.sink.reply = async (reply) => {
      held = await reply.body.next();
      await asyncConsumer.p;
      held.page.release();
    };
    const change = edit(h, 1, 1, A, sink);
    await h.exec.flush();
    expect(held.kind).toBe('page');
    w.crash();
    await h.advance(100);
    const observed = {
      state: w.state,
      ended: change.out.ended,
      forgotten: [...h.exec.forgotten],
      jobs: h.supervisor.counters().supervisor.jobs,
      operationsEnded: h.events.filter((e) => e.kind === 'operation-ended').length,
      readable: [...held.page.bytes],
    };
    asyncConsumer.resolve();
    await h.exec.flush();
    expect(observed.readable).toEqual([...change.data]);
    expect(observed.forgotten).toEqual([1]);
    expect(observed.operationsEnded).toBe(1);
  });
  test('direct cancellation before begin does not read the waiting body', async () => {
    const h = harness();
    await activate(h);
    const sink = recordingSink();
    let reads = 0;
    const send = h.supervisor.submit({
      kind: 'echo',
      ...A,
      request: 1,
      revision: 1,
      body: {
        maxBytes: 1,
        chunks: {
          *[Symbol.iterator]() {
            reads++;
            yield bytes(1);
          },
        },
      },
      sink: sink.sink,
    });
    expect(send.ok).toBe(true);
    expect(h.supervisor.cancel(A.session, 1)).toBe(true);
    await h.advance(400);
    const later = edit(h, 2);
    await h.exec.flush();
    expect(sink.ended[0].cause).toBe('cancelled');
    expect(reads).toBe(0);
    expect(later.out.ended[0].cause).toBe('completed');
  });
  test('a reply queued before a worker crash is suppressed once the operation ends', async () => {
    const h = harness({ compute: () => {} });
    await activate(h);
    const w = h.exec.workers[0];
    const order: string[] = [];
    w.pair.hold('a', true);
    const sink = recordingSink();
    sink.sink.reply = (reply) => {
      order.push('reply');
      reply.body.discard();
    };
    sink.sink.ended = (e) => order.push('end-' + e.cause);
    calc(h, 1, 1, A, sink);
    await h.exec.flush();
    expect(w.pair.queuedBytes('a')).toBeGreaterThan(0);
    w.pair.hold('a', false);
    w.pair.deliver();
    w.crash();
    await h.exec.flush();
    expect(order).toEqual(['end-lost']);
  });
  test('a reply queued before same-turn cancellation cannot reach its sink', async () => {
    const h = harness({ compute: () => {} });
    await activate(h);
    const w = h.exec.workers[0];
    const order: string[] = [];
    w.pair.hold('a', true);
    const sink = recordingSink();
    sink.sink.reply = (reply) => {
      order.push('reply');
      reply.body.discard();
    };
    sink.sink.ended = (e) => order.push('end-' + e.cause);
    calc(h, 1, 1, A, sink);
    await h.exec.flush();
    expect(w.pair.queuedBytes('a')).toBeGreaterThan(0);
    w.pair.hold('a', false);
    w.pair.deliver();
    h.supervisor.cancel(A.session, 1);
    await h.exec.flush();
    expect(order).toEqual(['end-cancelled']);
  });
  test('expired cancellation after a refused submit cannot retain the expired job', async () => {
    const h = harness(
      {},
      { limits: { ...SMALL, admission: { ...SMALL.admission, queueExpiryMs: 125 } } }
    );
    await activate(h);
    const w = h.exec.workers[0];
    w.pair.hold('b', true);
    edit(h, 1);
    const queued = edit(h, 2);
    await h.advance(126);
    const refused = edit(h, 1, 3);
    expect(refused.sent.ok).toBe(false);
    h.supervisor.cancel(A.session, 2);
    await h.advance(50);
    w.pair.hold('b', false);
    await h.exec.flush();
    expect(queued.out.ended).toHaveLength(1);
    expect(queued.out.ended[0].cause).toBe('expired');
    expect(h.supervisor.counters().supervisor.jobs).toBe(0);
  });
});

describe('charges and limits', () => {
  test('a missing final CPU sample keeps the executor charge on retry', async () => {
    const h = harness({ compute: wait }, { limits: SMALL });
    await activate(h);
    const w = h.exec.workers[0];
    const begin = w.begin.bind(w);
    w.begin = async (req) => {
      const begun = await begin(req);
      if (!begun.ok) return begun;
      const base = begun.value;
      // Exactly the operation record contract for a missing final sample in isolation/resident.ts.
      return {
        ok: true,
        value: {
          ...base,
          settled: base.settled.then((r) => ({
            ...r,
            cpuMicros: null,
            jobCpuMicros: r.cpuBudgetMicros,
          })),
        },
      };
    };
    calc(h, 1);
    await h.exec.flush();
    h.supervisor.cancel(A.session, 1);
    await h.exec.flush();
    const retry = calc(h, 1);
    await h.exec.flush();
    const first = h.supervisor.records()[0];
    h.supervisor.cancel(A.session, 1);
    await h.exec.flush();
    expect(first.cpuJobMicros).toBe(5000);
    expect(retry.sent).toMatchObject({ ok: false, admission: 'cpu-budget' });
  });
  test('unavailable memory after launch ages out of admission', async () => {
    const h = harness({}, { limits: { ...TINY, admission: { memorySampleMaxAgeMs: 100 } } });
    const script: { sampledMemoryBytes: number | null } = { sampledMemoryBytes: 1_048_576 };
    h.exec.scripts.push(script);
    await activate(h);
    script.sampledMemoryBytes = null;
    await h.advance(150);
    expect(edit(h, 1).sent).toMatchObject({ ok: false, admission: 'memory-unmeasured' });
  });
  test('lower I/O bounds preserve checkpoint paging or reject at compose time', async () => {
    const limits = { ...TINY, residency: { ...TINY.residency, ioChunkBytes: 8 } };
    if (!resolveSupervisorLimits(limits).ok) return;
    const h = harness(
      { checkpoint: () => ({ revision: 2, replayBoundary: 2, body: bytes(16) }) },
      { limits }
    );
    await activate(h);
    await activate(h, B);
    const opened = h.supervisor.open(C);
    await h.exec.flush();
    const result = await opened;
    expect(result.ok).toBe(true);
  });
  test('configured watchdog and sweep periods cannot exceed their limits', async () => {
    const proposed = resolveSupervisorLimits({ supervisor: { tickMs: 1000, sweepMs: 5000 } });
    expect(proposed.ok).toBe(false);
  });
  test('stale memory cannot be refreshed by simply reading the previous measurement', async () => {
    const h = harness({}, { limits: { ...TINY, admission: { memorySampleMaxAgeMs: 100 } } });
    await activate(h);
    const worker = h.exec.workers[0];
    // A cached record models the executor retaining its last non-null reading with no new sample.
    const cached = worker.record;
    Object.defineProperty(worker, 'record', { get: () => cached, configurable: true });
    await h.advance(150);
    const result = edit(h, 1);
    expect(result.sent).toMatchObject({ ok: false, admission: 'memory-unmeasured' });
  });
});

describe('wall budget includes the queue wait', () => {
  test('a calculation that waited 100 ms in admission gets the 400 ms left of its 500 ms', async () => {
    const h = harness({ compute: wait }, { limits: SMALL });
    await activate(h);
    const w = h.exec.workers[0];
    w.pair.hold('b', true);
    edit(h, 1);
    calc(h, 2);
    await h.advance(100);
    // Admission keeps the calculation queued while the edit holds the one slot.
    expect(w.begins).toHaveLength(1);
    w.pair.hold('b', false);
    await h.exec.flush();
    // The job elapsed deadline counts from the submit, queue wait included.
    expect(w.begins[1]?.elapsedRemainingMs).toBe(400);
    h.supervisor.cancel(A.session, 2);
    await h.exec.flush();
  });
});
