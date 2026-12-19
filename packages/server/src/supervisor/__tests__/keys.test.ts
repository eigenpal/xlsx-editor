/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Request keys against the activation, and host callbacks that residency events start. The
// supervisor reads a command once and refuses a tenant or workbook that the activation does not
// hold, before any lease or admission state. In process, with generated payloads.
import { describe, expect, test } from 'bun:test';
import type { Lease } from '../../residency/manager';
import type { SupervisorCommand } from '../supervisor-types';
import { Transitions, deferredSink, releaseLease } from '../wiring';
import { bytes, harness, recordingSink } from './fakes';
import { A, B, activate, calc, edit, handoff } from './scenarios';

describe('request key against the activation', () => {
  for (const field of ['tenant', 'workbook'] as const) {
    test(`a changed ${field} is refused before admission, and the right key still works`, async () => {
      const h = harness({}, { handoff });
      await activate(h);
      const wrong = edit(h, 1, 1, { ...A, [field]: A[field] + 1 });
      expect(wrong.sent).toMatchObject({ ok: false, reason: 'key-mismatch' });
      expect(h.supervisor.counters().admission.events.submitted).toBe(0);
      expect(h.supervisor.counters().residency.sessions.resident).toBe(1);
      const right = edit(h, 2, 1);
      expect(right.sent.ok).toBe(true);
      await h.exec.flush();
      expect(right.out.ended[0]?.cause).toBe('completed');
    });
  }

  test('each command field is read once', async () => {
    const h = harness({}, { handoff });
    await activate(h);
    const out = recordingSink();
    let reads = 0;
    const command = {
      kind: 'echo' as const,
      get tenant() {
        reads++;
        // A second read would see a different tenant.
        return reads === 1 ? A.tenant : A.tenant + 1;
      },
      workbook: A.workbook,
      session: A.session,
      request: 1,
      revision: 1,
      body: bytes(4, 1),
      sink: out.sink,
    } satisfies SupervisorCommand;
    expect(h.supervisor.submit(command).ok).toBe(true);
    expect(reads).toBe(1);
    await h.exec.flush();
    expect(out.ended[0]?.cause).toBe('completed');
  });

  test('a session id reused after close takes the key of its new activation', async () => {
    const h = harness({}, { handoff });
    await activate(h);
    expect((await h.supervisor.closeSession(A.session)).ok).toBe(true);
    const renamed = { tenant: 9, workbook: 99, session: A.session };
    await activate(h, renamed);
    expect(edit(h, 1, 1).sent).toMatchObject({ ok: false, reason: 'key-mismatch' });
    const right = edit(h, 2, 1, renamed);
    expect(right.sent.ok).toBe(true);
    await h.exec.flush();
    expect(right.out.ended[0]?.cause).toBe('completed');
  });

  test('a stale reopen with another key changes nothing for the resident activation', async () => {
    const h = harness({}, { handoff });
    await activate(h);
    const stale = await h.supervisor.open({ ...A, tenant: A.tenant + 5 });
    if (stale.ok) expect(stale.value.mode).toBe('resident');
    expect(edit(h, 1, 1, { ...A, tenant: A.tenant + 5 }).sent).toMatchObject({
      ok: false,
      reason: 'key-mismatch',
    });
    const right = edit(h, 2, 1);
    expect(right.sent.ok).toBe(true);
    await h.exec.flush();
    expect(right.out.ended[0]?.cause).toBe('completed');
  });

  test('an end callback under the same activation is checked like any request', async () => {
    const h = harness({}, { handoff });
    await activate(h);
    const out = recordingSink();
    const ended = out.sink.ended;
    let wrong: ReturnType<typeof edit> | undefined;
    let right: ReturnType<typeof edit> | undefined;
    out.sink.ended = (value) => {
      ended(value);
      wrong = edit(h, 2, 2, { ...A, workbook: A.workbook + 1 });
      right = edit(h, 3, 2);
    };
    edit(h, 1, 1, A, out);
    await h.exec.flush();
    expect(wrong?.sent).toMatchObject({ ok: false, reason: 'key-mismatch' });
    expect(right?.sent.ok).toBe(true);
    expect(right?.out.ended[0]?.cause).toBe('completed');
  });
});

describe('session number reuse after work', () => {
  const variants = [
    ['tenant', { ...A, tenant: A.tenant + 1 }],
    ['workbook', { ...A, workbook: A.workbook + 1 }],
    ['tenant and workbook', { ...B, session: A.session }],
  ] as const;
  for (const [name, key] of variants) {
    test(`a reopen with another ${name} is refused before a worker starts`, async () => {
      const h = harness({ compute: async () => undefined }, { handoff });
      await activate(h);
      const first = edit(h, 1, 1);
      await h.exec.flush();
      expect(first.out.ended[0]?.cause).toBe('completed');
      expect((await h.supervisor.closeSession(A.session)).ok).toBe(true);
      const workers = h.exec.workers.length;
      expect(await h.supervisor.open(key)).toMatchObject({ ok: false, reason: 'key-mismatch' });
      await h.exec.flush();
      expect(h.exec.workers).toHaveLength(workers);
      expect(h.supervisor.counters().residency.sessions.resident).toBe(0);
      const report = await h.supervisor.close();
      expect(report).toMatchObject({ sessionsRetained: 0, retainedStorageBytes: 0, heldSlots: 0 });
    });
  }

  test('the same key reopens after work, and its edit and computation run', async () => {
    const h = harness({ compute: async () => undefined }, { handoff });
    await activate(h);
    edit(h, 1, 1);
    await h.exec.flush();
    expect((await h.supervisor.closeSession(A.session)).ok).toBe(true);
    await activate(h);
    const next = edit(h, 2, 1);
    await h.exec.flush();
    const compute = calc(h, 3, 2);
    await h.exec.flush();
    expect(next.out.ended[0]?.cause).toBe('completed');
    expect(compute.out.ended[0]?.cause).toBe('completed');
  });

  test('a session number without earlier work takes any key', async () => {
    const h = harness({}, { handoff });
    await activate(h);
    expect((await h.supervisor.closeSession(A.session)).ok).toBe(true);
    const renamed = { ...B, session: A.session };
    await activate(h, renamed);
    const next = edit(h, 1, 1, renamed);
    await h.exec.flush();
    expect(next.out.ended[0]?.cause).toBe('completed');
  });
});

describe('session numbers that the workbook ledger expired', () => {
  /** One completed computation per session, each closed unless kept resident. */
  async function history(h: ReturnType<typeof harness>, sessions: number[], keep?: number) {
    for (const session of sessions) {
      const key = { ...A, session };
      await activate(h, key);
      const done = calc(h, 1, session, key);
      await h.exec.flush();
      expect(done.out.ended[0]?.cause).toBe('completed');
      if (session !== keep) expect((await h.supervisor.closeSession(session)).ok).toBe(true);
    }
  }

  async function refusedWithoutWorker(h: ReturnType<typeof harness>, session: number) {
    const before = h.supervisor.counters().residency;
    const opened = await h.supervisor.open({ ...A, session });
    await h.exec.flush();
    const after = h.supervisor.counters().residency;
    expect(opened).toMatchObject({ ok: false, reason: 'session-expired' });
    expect(after.launches).toBe(before.launches);
    expect(after.storage.chargedBytes).toBe(before.storage.chargedBytes);
  }

  test('an evicted session number is refused; kept and new numbers work', async () => {
    const h = harness({ compute: async () => undefined }, { handoff });
    await history(h, [101, 102, 103]);
    await refusedWithoutWorker(h, 101);
    for (const session of [102, 104]) {
      const key = { ...A, session };
      await activate(h, key);
      const next = edit(h, 111, 111, key);
      await h.exec.flush();
      expect(next.out.ended[0]?.cause).toBe('completed');
    }
    const report = await h.supervisor.close();
    expect(report).toMatchObject({ sessionsRetained: 0, retainedStorageBytes: 0, heldSlots: 0 });
  });

  test('malformed keys keep their validation reason after the session table turns over', async () => {
    const h = harness({ compute: async () => undefined }, { handoff });
    const check = async () => {
      const before = h.supervisor.counters().residency;
      for (const field of ['session', 'tenant', 'workbook'] as const) {
        for (const value of [0, -1, 0.5, 100.5, NaN, Infinity, Number.MAX_SAFE_INTEGER + 1]) {
          expect(await h.supervisor.open({ ...A, session: 102, [field]: value })).toEqual({
            ok: false,
            reason: 'residency',
            residency: 'invalid-argument',
          });
        }
      }
      expect(h.supervisor.counters().residency.launches).toBe(before.launches);
    };
    await check();
    await history(h, [101, 102, 103]);
    await check();
    expect((await h.supervisor.close()).retainedStorageBytes).toBe(0);
  });

  test('an unseen lower session number is refused when the session table is full', async () => {
    const h = harness({ compute: async () => undefined }, { handoff });
    await history(h, [102, 103]);
    await refusedWithoutWorker(h, 101);
  });

  test('a session still resident after its record expired gets an explicit reason', async () => {
    const h = harness({ compute: async () => undefined }, { handoff });
    await history(h, [101, 102, 103], 101);
    await refusedWithoutWorker(h, 101);
    const late = edit(h, 111, 111, { ...A, session: 101 });
    expect(late.sent).toMatchObject({
      ok: false,
      reason: 'admission',
      admission: 'request-expired',
    });
    const report = await h.supervisor.close();
    expect(report).toMatchObject({ sessionsRetained: 0, retainedStorageBytes: 0, heldSlots: 0 });
  });
});

describe('residency event callbacks', () => {
  test('a cancel from a residency event releases its lease, so the session closes', async () => {
    let armed = false;
    let cancelled = false;
    const h = harness(
      {},
      {
        handoff,
        onResidencyEvent: (event) => {
          if (armed && event.step === 'activate-begin') {
            armed = false;
            cancelled = h.supervisor.cancel(A.session, 2);
          }
        },
      }
    );
    await activate(h);
    const w = h.exec.workers[0];
    w.pair.hold('b', true);
    edit(h, 1);
    const queued = edit(h, 2);
    await h.exec.flush();
    armed = true;
    await activate(h, B);
    w.pair.hold('b', false);
    await h.advance(50);
    expect(cancelled).toBe(true);
    expect(queued.out.ended[0]?.cause).toBe('cancelled');
    expect((await h.supervisor.closeSession(A.session)).ok).toBe(true);
    const report = await h.supervisor.close();
    expect(report).toMatchObject({ sessionsRetained: 0, retainedStorageBytes: 0, heldSlots: 0 });
  });

  test('deferred delivery keeps order, waits for the caller, and counts a failing sink', async () => {
    const seen: number[] = [];
    let failures = 0;
    const sink = deferredSink<number>(
      (n) => {
        if (n === 2) throw new Error('test sink failure');
        seen.push(n);
      },
      () => failures++
    );
    sink(1);
    sink(2);
    sink(3);
    expect(seen).toEqual([]);
    await Promise.resolve();
    expect(seen).toEqual([1, 3]);
    expect(failures).toBe(1);
  });

  test('a lease release refused as reentrant is retried after the current turn', async () => {
    const results = [
      { ok: false as const, action: 1, reason: 'reentrant' as const },
      { ok: true as const, action: 2, value: undefined },
    ];
    let calls = 0;
    const lease = {
      release: () => results[calls++] ?? results[1],
    } as unknown as Lease;
    const transitions = new Transitions();
    releaseLease(lease, transitions);
    expect(calls).toBe(1);
    expect(transitions.size).toBe(1);
    await Promise.allSettled(transitions.pending());
    expect(calls).toBe(2);
    expect(transitions.size).toBe(0);
  });
});
