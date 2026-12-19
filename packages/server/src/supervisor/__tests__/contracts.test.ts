/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Consumer and storage contracts of the supervisor: a reply comes only for a decided operation
// and before `ended`, a held reply needs no transport, a retained reading is not a new one,
// shutdown closes a session that was still activating, and failed checkpoint transfers do not
// use up the active region. In process, with generated payloads.
import { describe, expect, test } from 'bun:test';
import type { IncomingBody } from '../../transport/incoming';
import { TINY, bytes, harness, recordingSink } from './fakes';
import { A, B, C, activate, edit, handoff } from './scenarios';

describe('reply and end', () => {
  test('an echo reply queued before a same-turn cancel never reaches its sink', async () => {
    const h = harness();
    await activate(h);
    const w = h.exec.workers[0];
    const order: string[] = [];
    w.pair.hold('a', true);
    const out = recordingSink();
    out.sink.reply = (reply) => {
      order.push('reply');
      reply.body.discard();
    };
    out.sink.ended = (end) => order.push(`end-${end.cause}`);
    edit(h, 1, 1, A, out);
    await h.exec.flush();
    expect(w.pair.queuedBytes('a')).toBeGreaterThan(0);
    w.pair.hold('a', false);
    w.pair.deliver();
    h.supervisor.cancel(A.session, 1);
    await h.exec.flush();
    expect(order).toEqual(['end-cancelled']);
  });

  test('a completed reply comes before its end and stays readable after it', async () => {
    const h = harness();
    await activate(h);
    const order: string[] = [];
    let body: IncomingBody | null = null;
    const out = recordingSink();
    out.sink.reply = (reply) => {
      order.push(`reply-${reply.status}`);
      body = reply.body;
    };
    out.sink.ended = (end) => order.push(`end-${end.cause}`);
    const idle = h.supervisor.counters().transport.reservedBytes;
    const { data } = edit(h, 1, 1, A, out);
    await h.exec.flush();
    expect(order).toEqual(['reply-ok', 'end-completed']);
    // The consumer read nothing yet: the operation ended and the executor entry is gone.
    expect(h.exec.forgotten).toEqual([1]);
    const read: number[] = [];
    const held = body as IncomingBody | null;
    if (held === null) throw new Error('no body');
    for (;;) {
      const next = await held.next();
      if (next.kind !== 'page') break;
      read.push(...next.page.bytes);
      next.page.release();
    }
    expect(read).toEqual([...data]);
    // The held reply holds no transport credit: the reservation is back at its idle value.
    expect(h.supervisor.counters().transport.reservedBytes).toBe(idle);
  });
});

describe('elapsed charges per input', () => {
  const BUDGET = {
    ...TINY,
    admission: { jobElapsedMs: 500, jobCpuMicros: 5000, queueExpiryMs: 450 },
    supervisor: { ...TINY.supervisor, maintenanceElapsedMs: 400, maintenanceCpuMicros: 4000 },
  };

  test('two edits at one input share their overlapping wait once', async () => {
    const h = harness({}, { limits: BUDGET });
    await activate(h);
    const w = h.exec.workers[0];
    w.pair.hold('b', true);
    const first = edit(h, 1, 1);
    const second = edit(h, 2, 1);
    await h.advance(100);
    h.supervisor.cancel(A.session, 1);
    w.pair.hold('b', false);
    await h.advance(20);
    await h.exec.flush();
    expect(first.out.ended[0]?.cause).toBe('cancelled');
    expect(second.out.ended[0]?.cause).toBe('completed');
    // Both were live from 0 to 120 ms: the interval counts once, so 380 of 500 ms are left.
    expect(w.begins[1]?.elapsedRemainingMs).toBe(380);
  });

  test('an idle gap before a retry at the same input costs nothing', async () => {
    const h = harness({}, { limits: BUDGET });
    await activate(h);
    const w = h.exec.workers[0];
    w.pair.hold('b', true);
    edit(h, 1, 1);
    await h.advance(100);
    h.supervisor.cancel(A.session, 1);
    w.pair.hold('b', false);
    await h.exec.flush();
    const charged = h.supervisor.records()[0]?.elapsedJobMs ?? -1;
    expect(charged).toBeGreaterThanOrEqual(100);
    await h.advance(1_000);
    const retry = edit(h, 2, 1);
    await h.exec.flush();
    expect(retry.out.ended[0]?.cause).toBe('completed');
    expect(w.begins[1]?.elapsedRemainingMs).toBe(500 - charged);
  });
});

describe('memory freshness', () => {
  test('a retained reading in a fresh record copy ages out of admission', async () => {
    const script: { samplesFail?: boolean } = {};
    const h = harness({}, { limits: { ...TINY, admission: { memorySampleMaxAgeMs: 100 } } });
    h.exec.scripts.push(script);
    await activate(h);
    expect(edit(h, 1).sent.ok).toBe(true);
    await h.exec.flush();
    // The value stays, but its reading count does not advance: it is not a new measurement.
    script.samplesFail = true;
    await h.advance(150);
    expect(edit(h, 2).sent).toMatchObject({ ok: false, admission: 'memory-unmeasured' });
    script.samplesFail = false;
    await h.advance(60);
    expect(edit(h, 3).sent.ok).toBe(true);
  });
});

describe('closure during activation', () => {
  test('shutdown waits for an activation in flight and hands its session off', async () => {
    const handed: number[] = [];
    const script: { sampledMemoryBytes: number | null } = { sampledMemoryBytes: null };
    const h = harness(
      {},
      {
        handoff: async (context) => {
          handed.push(context.session);
          return handoff();
        },
      }
    );
    h.exec.scripts.push(script);
    const opening = h.supervisor.open(A);
    await h.exec.flush();
    // The launch waits for its first outside reading. Shutdown starts meanwhile.
    const closing = h.supervisor.close();
    script.sampledMemoryBytes = 1024 * 1024;
    await h.advance(200);
    const opened = await opening;
    const report = await closing;
    expect(opened.ok).toBe(true);
    expect(handed).toEqual([A.session]);
    expect(report).toMatchObject({ sessionsRetained: 0, retainedStorageBytes: 0, heldSlots: 0 });
    expect(h.supervisor.counters().residency.residentWorkers).toBe(0);
  });
});

describe('checkpoint transfer failures', () => {
  /**
   * Arms one sync failure for the next checkpoint transfer only: the first sync after the
   * transfer writes. A later sync, such as the region rollback, succeeds.
   */
  function armedStore(h: ReturnType<typeof harness>) {
    const write = h.store.write.bind(h.store);
    const sync = h.store.sync.bind(h.store);
    const state = { armNext: false, armed: false, refusals: 0 };
    h.store.write = async (region, offset, data) => {
      if (state.armNext) {
        state.armNext = false;
        state.armed = true;
      }
      await write(region, offset, data);
    };
    h.store.sync = async () => {
      if (state.armed) {
        state.armed = false;
        state.refusals++;
        throw new Error('test sync refusal');
      }
      await sync();
    };
    return state;
  }

  async function evictionAttempts(limits: typeof TINY, body: number, failures: number) {
    let made = 0;
    const h = harness(
      {
        checkpoint: () => ({ revision: 2, replayBoundary: 2, body: bytes(body, ++made) }),
        restore: async ({ body: input }) => input.discard(),
      },
      { limits }
    );
    const store = armedStore(h);
    await activate(h);
    await activate(h, B);
    const results: boolean[] = [];
    for (let i = 0; i <= failures; i++) {
      store.armNext = i < failures;
      const attempt = h.supervisor.open(C);
      await h.exec.flush();
      results.push((await attempt).ok);
    }
    return { h, store, results };
  }

  test('one failure at each of six 1 KiB transfers leaves room for the next checkpoint', async () => {
    // Six failed 1 KiB transfers would fill the 4 KiB active region without the rollback.
    const { h, store, results } = await evictionAttempts(TINY, 1024, 6);
    expect(store.refusals).toBe(6);
    expect(results).toEqual([false, false, false, false, false, false, true]);
    expect(h.supervisor.counters().supervisor.events.checkpointsFailed).toBe(6);
  });

  test('pages larger than the storage chunk survive repeated transfer failures', async () => {
    const limits = { ...TINY, residency: { ...TINY.residency, ioChunkBytes: 8 } };
    const { store, results } = await evictionAttempts(limits, 64, 3);
    expect(store.refusals).toBe(3);
    expect(results).toEqual([false, false, false, true]);
  });

  test('the original control: four sync refusals, then a checkpoint that fits', async () => {
    let made = 0;
    const h = harness({
      checkpoint: () => ({ revision: 2, replayBoundary: 2, body: bytes(1024, ++made) }),
      restore: async ({ body }) => body.discard(),
    });
    const sync = h.store.sync.bind(h.store);
    let failures = 4;
    h.store.sync = async () => {
      if (failures-- > 0) throw new Error('test sync refusal');
      await sync();
    };
    await activate(h);
    await activate(h, B);
    const results: boolean[] = [];
    for (let i = 0; i < 5; i++) {
      const attempt = h.supervisor.open(C);
      await h.exec.flush();
      results.push((await attempt).ok);
    }
    expect(results[4]).toBe(true);
  });
});
