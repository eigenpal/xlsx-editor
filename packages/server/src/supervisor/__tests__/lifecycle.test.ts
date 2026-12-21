/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Lifecycle scenarios from the supervisor review: shutdown and session close seal intake at
// once, every close joins one report, reaps confirm only their own candidates, and storage
// owners close through their handoff.
import { describe, expect, test } from 'bun:test';
import { bytes, harness, recordingSink } from './fakes';
import { A, B, C, activate, calc, edit, handoff, hold, wait } from './scenarios';

describe('shutdown and session close', () => {
  test('a same-turn shutdown seals open and submit before it waits', async () => {
    const h = harness({ compute: wait });
    await activate(h);
    const first = calc(h, 1);
    await h.exec.flush();
    const closing = h.supervisor.close();
    const late = edit(h, 2);
    const opening = h.supervisor.open(B);
    await h.advance(100);
    const actual = {
      late: late.sent,
      opened: await opening,
      report: await closing,
      first: first.out.ended,
      lateEnd: late.out.ended,
      workers: h.exec.workers.length,
      held: h.supervisor.counters().residency.residentWorkers,
    };
    expect(actual.late).toMatchObject({ ok: false, reason: 'closed' });
    expect(actual.opened).toMatchObject({ ok: false, reason: 'closed' });
    expect(actual.held).toBe(0);
  });
  test('concurrent close callers join the existing shutdown', async () => {
    const h = harness({ compute: wait });
    await activate(h);
    calc(h, 1);
    await h.exec.flush();
    const closing = h.supervisor.close();
    const repeated = h.supervisor.close();
    const early = await Promise.race([repeated, Promise.resolve('waiting')]);
    await h.advance(100);
    const actual = { early, first: await closing, second: await repeated };
    expect(actual.early).toBe('waiting');
    expect(actual.second).toEqual(actual.first);
  });
  test('a verified shutdown returns the worker reservation', async () => {
    const h = harness({}, { handoff });
    await activate(h);
    await h.supervisor.close();
    const { residency } = h.supervisor.counters();
    expect(residency.residentWorkers).toBe(0);
  });
  test('a session close seals only the closing session', async () => {
    const h = harness({ compute: wait }, { handoff });
    await activate(h);
    await activate(h, B);
    calc(h, 1);
    await h.exec.flush();
    const closing = h.supervisor.closeSession(A.session);
    const late = edit(h, 2);
    const other = edit(h, 1, 1, B);
    await h.advance(100);
    const actual = {
      late: late.sent,
      lateEnd: late.out.ended,
      other: other.out.ended,
      report: await closing,
    };
    expect(actual.late.ok).toBe(false);
    expect(actual.report.ok).toBe(true);
    expect(actual.other[0].cause).toBe('completed');
  });
  test('a clean reap confirms only workers in that reap', async () => {
    const h = harness();
    h.exec.scripts.push({ cleanup: 'group-remains' }, { cleanup: 'group-remains' });
    await activate(h);
    await activate(h, B);
    const first = hold<'clean'>();
    let reaps = 0;
    h.exec.reap = async () => (++reaps === 1 ? first.p : 'leftovers');
    h.exec.workers[0].crash();
    await h.advance(1050);
    expect(reaps).toBe(1);
    h.exec.workers[1].crash();
    await h.exec.flush();
    expect(h.supervisor.counters().supervisor.unconfirmedReclaims).toBe(2);
    first.resolve('clean');
    await h.exec.flush();
    const { supervisor, residency } = h.supervisor.counters();
    expect(supervisor.events.reclaimConfirmed).toBe(1);
    expect(residency.residentWorkers).toBe(1);
    expect(supervisor.unconfirmedReclaims).toBe(1);
  });
  test('a loss during a slow handoff stays eligible for the next reap', async () => {
    const hand = hold<{ kind: 'handed-off' }>();
    const h = harness({}, { handoff: () => hand.p });
    h.exec.scripts.push({ cleanup: 'group-remains' });
    await activate(h);
    const closing = h.supervisor.closeSession(A.session);
    await h.exec.flush();
    h.exec.workers[0].crash();
    await h.advance(1050);
    hand.resolve({ kind: 'handed-off' });
    await h.advance(1200);
    const after = h.supervisor.counters();
    expect(after.residency.residentWorkers).toBe(0);
    expect(await closing).toMatchObject({ ok: false, residency: 'exit-unconfirmed' });
  });
  test('a recovery from the loss callback cannot report a gone resident', async () => {
    const h = harness({ compute: wait });
    await activate(h);
    let recovery: any;
    h.supervisor.submit({
      kind: 'compute',
      ...A,
      request: 1,
      revision: 1,
      sink: {
        ended() {
          recovery = h.supervisor.open(A);
        },
      },
    });
    await h.exec.flush();
    h.exec.workers[0].crash();
    await h.exec.flush();
    const actual = { open: await recovery, next: edit(h, 2).sent, workers: h.exec.workers.length };
    expect(!actual.open.ok || actual.next.ok).toBe(true);
  });
  test('control, handoff and reclaim complete when there is no overlap', async () => {
    const h = harness({}, { handoff });
    h.exec.scripts.push({ cleanup: 'group-remains' });
    await activate(h);
    const result = await h.supervisor.closeSession(A.session);
    expect(result).toMatchObject({ ok: false, residency: 'exit-unconfirmed' });
    await h.advance(1100);
    expect(h.supervisor.counters().residency.residentWorkers).toBe(0);
    expect(h.supervisor.counters().supervisor.events.reclaimConfirmed).toBe(1);
    await activate(h, A);
  });
});

describe('close joins handoffs and storage owners', () => {
  test('a concurrent session handoff completes before shutdown returns', async () => {
    const delayed = hold<{ kind: 'handed-off' }>();
    const h = harness({}, { handoff: () => delayed.p });
    await activate(h);
    const handoffClose = h.supervisor.closeSession(A.session);
    await h.exec.flush();
    const shutdown = h.supervisor.close();
    await h.exec.flush();
    const early = await Promise.race([shutdown, Promise.resolve('waiting')]);
    delayed.resolve({ kind: 'handed-off' });
    await h.advance(100);
    const after = h.supervisor.counters().residency;
    expect(early).toBe('waiting');
    expect(after.residentWorkers).toBe(0);
    expect((await handoffClose).ok).toBe(true);
  });
  test('completed handoffs release reservations for stored and active sessions', async () => {
    const handed: number[] = [];
    const h = harness(
      { checkpoint: () => ({ revision: 2, replayBoundary: 1, body: bytes(16) }) },
      {
        handoff: async (c) => {
          handed.push(c.session);
          return handoff();
        },
      }
    );
    await activate(h);
    await activate(h, B);
    await activate(h, C);
    expect(h.supervisor.counters().residency.sessions.stored).toBe(1);
    const report = await h.supervisor.close();
    expect(report).toMatchObject({ sessionsRetained: 0, retainedStorageBytes: 0, heldSlots: 0 });
    const after = h.supervisor.counters().residency;
    expect(after.storage.chargedBytes).toBe(0);
    expect(handed.sort()).toEqual([101, 202, 303]);
  });
  test('completed handoffs release retained storage for detached sessions', async () => {
    const h = harness({}, { handoff });
    await activate(h);
    h.exec.workers[0].crash();
    await h.exec.flush();
    expect(h.supervisor.counters().residency.sessions.detached).toBe(1);
    const report = await h.supervisor.close();
    expect(report).toMatchObject({ sessionsRetained: 0, retainedStorageBytes: 0, heldSlots: 0 });
    const after = h.supervisor.counters().residency;
    expect(after.storage.chargedBytes).toBe(0);
  });
  test('reentrant close joins the same report during a queued job end', async () => {
    const h = harness({}, { handoff });
    await activate(h);
    const w = h.exec.workers[0];
    w.pair.hold('b', true);
    edit(h, 1);
    let repeated: any;
    const out = recordingSink();
    out.sink.ended = () => {
      repeated = h.supervisor.close();
    };
    edit(h, 2, 2, A, out);
    const closing = h.supervisor.close();
    w.pair.hold('b', false);
    await h.advance(100);
    const first = await closing;
    const second = await repeated;
    expect(second).toEqual(first);
  });
  test('authenticated session close after shutdown yields a closed result without invoking the handoff', async () => {
    let count = 0;
    const h = harness(
      {},
      {
        handoff: async () => {
          count++;
          return { kind: 'refused' };
        },
      }
    );
    await activate(h);
    await h.supervisor.close();
    const before = count;
    const late = await h.supervisor.closeSession(A.session);
    expect(count).toBe(before);
    expect(late).toMatchObject({ ok: false, reason: 'closed' });
  });
});

describe('slots, cancellation and handoff controls', () => {
  test('a later admission cannot take a lost worker slot until confirmed', async () => {
    const h = harness({ compute: wait }, { handoff });
    h.exec.scripts.push({ cleanup: 'group-remains' });
    await activate(h);
    await activate(h, B);
    calc(h, 1, 1, B);
    h.exec.reapCode = 'leftovers';
    h.exec.workers[0].crash();
    await h.advance(1100);
    expect(await h.supervisor.open(C)).toMatchObject({ ok: false, residency: 'capacity' });
    expect(h.exec.workers).toHaveLength(2);
    h.exec.reapCode = 'clean';
    await h.advance(1000);
    expect(h.supervisor.counters().residency.residentWorkers).toBe(1);
    expect((await h.supervisor.closeSession(A.session)).ok).toBe(true);
    await activate(h, C);
    expect(h.exec.workers).toHaveLength(3);
    expect(h.supervisor.counters().residency.residentWorkers).toBe(2);
    h.supervisor.cancel(B.session, 1);
    await h.exec.flush();
  });
  test('queued cancellation preserves writer order and skips its body', async () => {
    const h = harness();
    await activate(h);
    const w = h.exec.workers[0];
    w.pair.hold('b', true);
    const first = edit(h, 1);
    const out = recordingSink();
    let pulls = 0;
    h.supervisor.submit({
      kind: 'echo',
      ...A,
      request: 2,
      revision: 2,
      body: {
        maxBytes: 4,
        chunks: {
          *[Symbol.iterator]() {
            pulls++;
            yield bytes(4);
          },
        },
      },
      sink: out.sink,
    });
    const third = edit(h, 3);
    expect(h.supervisor.cancel(A.session, 2)).toBe(true);
    expect(h.supervisor.cancel(A.session, 2)).toBe(false);
    w.pair.hold('b', false);
    await h.exec.flush();
    expect(h.events.filter((e) => e.kind === 'operation-began').map((e) => e.job)).toEqual([1, 3]);
    expect(first.out.ended[0].cause).toBe('completed');
    expect(out.ended).toHaveLength(1);
    expect(out.ended[0].cause).toBe('cancelled');
    expect(third.out.ended[0].cause).toBe('completed');
    expect(pulls).toBe(0);
  });
  test('one coalesced calculation holds one execution, CPU record and release', async () => {
    const finished = hold<void>();
    const h = harness({ compute: () => finished.p });
    await activate(h);
    const first = calc(h, 1, 1);
    const second = calc(h, 2, 1);
    await h.exec.flush();
    h.exec.workers[0].burn(430);
    finished.resolve();
    await h.exec.flush();
    expect(first.out.ended[0].cause).toBe('completed');
    expect(second.out.ended[0].cause).toBe('completed');
    expect(second.sent).toMatchObject({ ok: true, outcome: 'coalesced' });
    expect(h.supervisor.records().length).toBe(1);
    expect(h.supervisor.records()[0]).toMatchObject({ cpuJobMicros: 430, contributors: 2 });
    expect(h.exec.forgotten).toEqual([1]);
  });
  test('a refused handoff preserves the live session and next valid edit', async () => {
    const h = harness();
    await activate(h);
    expect(await h.supervisor.closeSession(A.session)).toMatchObject({
      ok: false,
      residency: 'handoff-failed',
    });
    const accepted = edit(h, 1);
    await h.exec.flush();
    expect(accepted.out.ended[0].cause).toBe('completed');
    expect(h.supervisor.counters().residency.residentWorkers).toBe(1);
  });
  test('memory pressure refuses before pulling a body and clears on a fresh small reading', async () => {
    const h = harness();
    const script = { sampledMemoryBytes: 1_048_576 };
    h.exec.scripts.push(script);
    await activate(h);
    script.sampledMemoryBytes = 768 * 1024 * 1024;
    await h.advance(50);
    let pulls = 0;
    const refused = h.supervisor.submit({
      kind: 'echo',
      ...A,
      request: 1,
      revision: 1,
      body: {
        maxBytes: 4,
        chunks: {
          *[Symbol.iterator]() {
            pulls++;
            yield bytes(4);
          },
        },
      },
      sink: recordingSink().sink,
    });
    expect(refused).toMatchObject({ ok: false, admission: 'memory-soft-limit' });
    expect(pulls).toBe(0);
    script.sampledMemoryBytes = 1_048_576;
    await h.advance(50);
    const resubmitted = edit(h, 1);
    await h.exec.flush();
    expect(resubmitted.out.ended[0].cause).toBe('completed');
  });
  test('an acknowledged cancellation does not kill a subsequent operation', async () => {
    const h = harness({ compute: wait });
    await activate(h);
    const old = calc(h, 1);
    await h.exec.flush();
    expect(h.supervisor.cancel(A.session, 1)).toBe(true);
    await h.exec.flush();
    const fresh = calc(h, 2);
    await h.advance(300);
    expect(old.out.ended[0].cause).toBe('cancelled');
    expect(fresh.out.ended).toEqual([]);
    expect(h.exec.workers[0].state).toBe('busy');
    h.supervisor.cancel(A.session, 2);
    await h.exec.flush();
    expect(h.exec.forgotten).toEqual([1, 2]);
  });
  test('work and reservations return to zero across repeated handoffs', async () => {
    const h = harness({}, { handoff });
    for (let i = 1; i <= 5; i++) {
      const key = { ...A, workbook: i, session: i };
      await activate(h, key);
      const job = edit(h, 1, 1, key);
      await h.exec.flush();
      expect(job.out.ended[0].cause).toBe('completed');
      expect((await h.supervisor.closeSession(i)).ok).toBe(true);
      const c = h.supervisor.counters();
      expect(c.residency.residentWorkers).toBe(0);
      expect(c.residency.storage.chargedBytes).toBe(0);
      expect(c.transport.reservedBytes).toBe(0);
      expect(c.supervisor.jobs).toBe(0);
    }
    expect(h.exec.forgotten.length).toBe(5);
  });
});
