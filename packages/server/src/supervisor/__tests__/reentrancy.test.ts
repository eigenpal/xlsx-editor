/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Callbacks that run inside supervisor transitions: sink end callbacks during a session close,
// telemetry callbacks at an operation end, and residency transitions that are still running at
// shutdown. In process, with generated payloads and the manual clock.
import { describe, expect, test } from 'bun:test';
import type { SessionResult } from '../supervisor-types';
import { TINY, bytes, harness, recordingSink } from './fakes';
import { A, B, activate, calc, edit, handoff, hold } from './scenarios';

const SMALL = {
  ...TINY,
  admission: { jobElapsedMs: 500, jobCpuMicros: 5000, queueExpiryMs: 450 },
  supervisor: { ...TINY.supervisor, maintenanceElapsedMs: 400, maintenanceCpuMicros: 4000 },
};
const AGE = {
  ...TINY,
  residency: { ...TINY.residency, idleWorkerTimeoutMs: 10_000, idleRetentionMs: 10_000 },
};
const checkpoint = () => ({ revision: 2, replayBoundary: 2, body: bytes(28) });

describe('session close and sink callbacks', () => {
  test('an end callback inside the synchronous cancellation sees the session seal', async () => {
    const h = harness({}, { limits: SMALL, handoff });
    await activate(h);
    const w = h.exec.workers[0];
    w.pair.hold('b', true);
    edit(h, 1);
    const queued = recordingSink();
    const ended = queued.sink.ended;
    let nested: ReturnType<typeof edit> | undefined;
    let reopened: Promise<unknown> | undefined;
    queued.sink.ended = (value) => {
      ended(value);
      nested = edit(h, 3);
      reopened = h.supervisor.open(A);
    };
    edit(h, 2, 2, A, queued);
    const closing = h.supervisor.closeSession(A.session);
    // The queued edit ended inside the call, before it returned.
    expect(queued.ended[0]?.cause).toBe('cancelled');
    expect(nested?.sent).toMatchObject({ ok: false, reason: 'session-busy' });
    expect(await reopened).toMatchObject({ ok: false, reason: 'session-busy' });
    w.pair.hold('b', false);
    await h.advance(50);
    expect((await closing).ok).toBe(true);
  });

  test('a close requested again from an end callback shares the same result', async () => {
    const h = harness({}, { limits: SMALL, handoff });
    await activate(h);
    const w = h.exec.workers[0];
    w.pair.hold('b', true);
    edit(h, 1);
    const queued = recordingSink();
    let again: Promise<SessionResult<void>> | undefined;
    queued.sink.ended = () => {
      again = h.supervisor.closeSession(A.session);
    };
    edit(h, 2, 2, A, queued);
    const closing = h.supervisor.closeSession(A.session);
    expect(again).toBe(closing);
    expect(h.supervisor.closeSession(A.session)).toBe(closing);
    w.pair.hold('b', false);
    await h.advance(50);
    expect((await closing).ok).toBe(true);
  });

  test('a failed close clears its seal, so the session works and closes again', async () => {
    let refuse = true;
    const h = harness(
      {},
      { handoff: async () => (refuse ? { kind: 'refused' as const } : handoff()) }
    );
    await activate(h);
    const first = await h.supervisor.closeSession(A.session);
    expect(first).toMatchObject({ ok: false, residency: 'handoff-failed' });
    const later = edit(h, 1);
    expect(later.sent.ok).toBe(true);
    await h.exec.flush();
    expect(later.out.ended[0]?.cause).toBe('completed');
    refuse = false;
    expect((await h.supervisor.closeSession(A.session)).ok).toBe(true);
  });
});

describe('reply release after the admission decision', () => {
  test('a compute that admission cancels for a missing final CPU reading shows no reply', async () => {
    const h = harness({ compute: async () => undefined }, { limits: SMALL, handoff });
    await activate(h);
    const w = h.exec.workers[0];
    const begin = w.begin.bind(w);
    w.begin = async (request) => {
      const begun = await begin(request);
      if (!begun.ok) return begun;
      const base = begun.value;
      const settled = base.settled.then((r) => ({
        ...r,
        cpuMicros: null,
        jobCpuMicros: r.cpuBudgetMicros,
      }));
      return { ok: true, value: { ...base, settled } };
    };
    const first = calc(h, 1);
    await h.exec.flush();
    expect(first.out.reply).toBeNull();
    expect(first.out.ended).toEqual([
      {
        cause: 'cancelled',
        cancelReason: 'cpu-budget',
        invalidationsRetained: true,
        shutdown: false,
      },
    ]);
    expect(h.supervisor.counters().supervisor.events.repliesWithheld).toBe(1);
  });

  test('a cancel from the operation-ended event withholds the held reply', async () => {
    let cancelled: boolean | undefined;
    const h = harness(
      { compute: async () => undefined },
      {
        limits: SMALL,
        handoff,
        onEvent: (event) => {
          if (event.kind === 'operation-ended') cancelled = h.supervisor.cancel(A.session, 1);
        },
      }
    );
    await activate(h);
    const first = calc(h, 1);
    await h.exec.flush();
    expect(cancelled).toBe(true);
    expect(first.out.reply).toBeNull();
    expect(first.out.ended[0]?.cause).toBe('cancelled');
  });

  test('a reply callback cannot cancel its job or get a second reply', async () => {
    const h = harness({}, { limits: SMALL, handoff });
    await activate(h);
    const out = recordingSink();
    const order: string[] = [];
    let cancelled: boolean | undefined;
    out.sink.reply = (reply) => {
      order.push(`reply-${reply.status}`);
      cancelled = h.supervisor.cancel(A.session, 1);
      reply.body.discard();
    };
    out.sink.ended = (end) => order.push(`end-${end.cause}`);
    edit(h, 1, 1, A, out);
    await h.exec.flush();
    expect(cancelled).toBe(false);
    expect(order).toEqual(['reply-ok', 'end-completed']);
    expect(h.supervisor.counters().supervisor.events.repliesDelivered).toBe(1);
  });
});

describe('shutdown joins transitions already running', () => {
  test('a handoff that idle expiry started finishes before the report', async () => {
    const ready = hold<{ kind: 'handed-off' }>();
    const reasons: string[] = [];
    const h = harness(
      { checkpoint },
      {
        limits: AGE,
        handoff: async (context) => {
          reasons.push(context.reason);
          return ready.p;
        },
      }
    );
    await activate(h);
    await h.advance(10_000);
    await h.exec.flush();
    await h.advance(10_000);
    await h.exec.flush();
    expect(reasons).toEqual(['expire']);
    let report: unknown;
    const closing = h.supervisor.close().then((r) => {
      report = r;
    });
    await h.exec.flush();
    expect(report).toBeUndefined();
    ready.resolve({ kind: 'handed-off' });
    await h.exec.flush();
    await closing;
    expect(report).toMatchObject({ sessionsRetained: 0, retainedStorageBytes: 0, heldSlots: 0 });
    expect(reasons).toEqual(['expire']);
  });

  test('a pressure checkpoint in progress finishes, then its session closes', async () => {
    const ready = hold<void>();
    const reasons: string[] = [];
    const h = harness(
      { checkpoint },
      {
        limits: AGE,
        handoff: async (context) => {
          reasons.push(context.reason);
          return handoff();
        },
      }
    );
    await activate(h);
    let writes = 0;
    const write = h.store.write.bind(h.store);
    h.store.write = async (...args) => {
      writes++;
      await ready.p;
      await write(...args);
    };
    const worker = h.exec.workers[0];
    if (worker === undefined) throw new Error('worker');
    worker.pressure = 'recycle-soon';
    await h.advance(50);
    expect(writes).toBe(1);
    let report: unknown;
    const closing = h.supervisor.close().then((r) => {
      report = r;
    });
    await h.exec.flush();
    expect(report).toBeUndefined();
    ready.resolve();
    await h.exec.flush();
    await closing;
    expect(report).toMatchObject({ sessionsRetained: 0, retainedStorageBytes: 0, heldSlots: 0 });
    expect(reasons).toEqual(['close']);
  });
});

describe('caller objects and intake signals', () => {
  test('open reads the session key once', async () => {
    const key = { ...A };
    const handed: number[] = [];
    const h = harness(
      { checkpoint },
      {
        limits: AGE,
        handoff: async (context) => {
          handed.push(context.session);
          return handoff();
        },
      }
    );
    const opening = h.supervisor.open(key);
    key.session = B.session;
    await h.exec.flush();
    expect((await opening).ok).toBe(true);
    await h.advance(10_000);
    await h.exec.flush();
    const report = await h.supervisor.close();
    expect(handed).toEqual([A.session]);
    expect(report).toMatchObject({ sessionsRetained: 0, retainedStorageBytes: 0, heldSlots: 0 });
  });

  test('a resume queued before an end callback refills the edit queue is dropped', async () => {
    const resumes: number[] = [];
    const h = harness(
      {},
      {
        handoff,
        onIntakeOpen: () => resumes.push(h.supervisor.counters().supervisor.jobs),
      }
    );
    await activate(h);
    const out = recordingSink();
    const ended = out.sink.ended;
    let refill: ReturnType<typeof edit> | undefined;
    out.sink.ended = (value) => {
      ended(value);
      refill = edit(h, 7);
    };
    edit(h, 1, 1, A, out);
    const others = Array.from({ length: 5 }, (_, i) => edit(h, i + 2));
    expect(others[4]?.sent).toMatchObject({ ok: true, intake: 'paused' });
    await h.exec.flush();
    expect(refill?.sent).toMatchObject({ ok: true, intake: 'paused' });
    // One resume only, after the refilled queue drained below the limit again.
    expect(resumes).toEqual([5]);
  });

  test('a submit that replaces an expired queued edit keeps intake paused', async () => {
    const resumes: number[] = [];
    const limits = { ...SMALL, admission: { ...SMALL.admission, queueExpiryMs: 125 } };
    const h = harness(
      {},
      { limits, handoff, onIntakeOpen: () => resumes.push(h.supervisor.counters().supervisor.jobs) }
    );
    await activate(h);
    const w = h.exec.workers[0];
    w.pair.hold('b', true);
    edit(h, 1);
    const second = edit(h, 2);
    await h.advance(50);
    const others = Array.from({ length: 4 }, (_, i) => edit(h, i + 3));
    expect(others[3]?.sent).toMatchObject({ ok: true, intake: 'paused' });
    await h.advance(76);
    // This submit first expires edit 2 (which reopens intake), then fills the queue again.
    const replacement = edit(h, 7);
    expect(replacement.sent).toMatchObject({ ok: true, intake: 'paused' });
    expect(second.out.ended).toMatchObject([{ cause: 'expired' }]);
    expect(resumes).toEqual([]);
    w.pair.hold('b', false);
    await h.exec.flush();
    expect(resumes).toEqual([5]);
  });
});
