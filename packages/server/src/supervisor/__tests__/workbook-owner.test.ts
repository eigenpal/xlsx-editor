/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Regression cases for host gates: only the open that owns an activation guards its launch, an
// operation that a gate stops is no attempt, the clock after a slow gate, and a gate that returns a
// rejected promise. Synthetic inputs, a manual clock and the fake executor only.
import { describe, expect, test } from 'bun:test';
import {
  BYTES,
  type Host,
  KEY,
  input,
  open,
  query,
  read,
  settle,
  workbookHost,
} from './workbook-host';

const finish = (h: Host) => settle(h, h.supervisor.close());

/** A stored session of `KEY` without a worker: after a loss (recover) or an eviction (restore). */
async function storedSession(method: 'loss' | 'evict') {
  const { h } = workbookHost();
  await open(h, { ...KEY, input: input(BYTES) });
  if (method === 'loss') h.exec.workers[0]!.crash();
  else h.exec.workers[0]!.pressure = 'recycle-soon';
  await h.advance(200);
  return h;
}

describe('the owner of an activation', () => {
  test('a contender that residency refused and whose gate then denies leaves the owner alone', async () => {
    for (const method of ['loss', 'evict'] as const)
      for (let delay = 0; delay < 48; delay++) {
        const h = await storedSession(method);
        let second = true;
        const first = h.supervisor.open({ ...KEY, checkExecution: () => true });
        for (let k = 0; k < delay; k++) await Promise.resolve();
        const other = h.supervisor.open({ ...KEY, checkExecution: () => second });
        await Promise.resolve();
        second = false;
        const [a, b] = await settle(h, Promise.all([first, other]));
        expect([method, delay, a.ok]).toEqual([method, delay, true]);
        expect(b).toMatchObject({ ok: false, residency: 'session-busy' });
        expect(h.exec.workers.length).toBe(2);
        await finish(h);
      }
  });

  test('the owner gate alone decides, and a denied owner gets execution-denied', async () => {
    const h = await storedSession('loss');
    const calls: string[] = [];
    const gate = (name: string, answer: boolean) => () => (calls.push(name), answer);
    const first = h.supervisor.open({ ...KEY, checkExecution: gate('owner', false) });
    const other = h.supervisor.open({ ...KEY, checkExecution: gate('contender', true) });
    const [a, b] = await settle(h, Promise.all([first, other]));
    expect(a).toMatchObject({ ok: false, reason: 'execution-denied' });
    expect(b).toMatchObject({ ok: false, residency: 'session-busy' });
    expect(calls).toEqual(['owner']);
    expect(h.exec.workers.length).toBe(1);
    expect((await open(h, KEY)).ok).toBe(true);
    await finish(h);
  });
});

describe('operations that a gate stops', () => {
  test('are no attempts: later reads of the same input still run', async () => {
    for (const denied of [3, 4, 6]) {
      const { h } = workbookHost();
      await open(h, { ...KEY, input: input(BYTES) });
      for (let request = 1; request <= denied; request++) {
        const data = await read(h, request, query(1), { checkExecution: () => false });
        expect(data.out.ended[0]?.cause).toBe('cancelled');
      }
      const stopped = h.supervisor.records().filter((r) => r.cause === 'cancelled');
      expect(stopped.map((r) => r.cancelReason)).toEqual(Array(denied).fill('client'));
      for (let request = 100; request < 104; request++) {
        const data = await read(h, request, query(1));
        expect([denied, request, data.pages.length]).toEqual([denied, request, 1]);
      }
      await finish(h);
    }
  });

  test('read the clock after the gate: a slow gate shortens or ends the operation', async () => {
    // `advance` fires the due timers; `skew` moves the time without any timer callback.
    for (const mode of ['advance', 'skew'] as const)
      for (const delayMs of [0, 38_000, 60_001]) {
        const { h } = workbookHost();
        await open(h, { ...KEY, input: input(BYTES) });
        const worker = h.exec.workers[0]!;
        const begins = worker.begins.length;
        const checkExecution = () => {
          const now = h.clock.now.bind(h.clock);
          if (mode === 'advance') h.clock.advance(delayMs);
          else h.clock.now = () => now() + delayMs;
          return true;
        };
        const data = await read(h, 1, query(1), { checkExecution });
        const began = worker.begins.slice(begins);
        if (delayMs < 60_000) {
          expect(began.map((b) => b.elapsedRemainingMs)).toEqual([60_000 - delayMs]);
          expect(data.pages.length).toBe(1);
        } else {
          expect(began).toEqual([]);
          expect(data.out.ended[0]?.cause).toBe('cancelled');
          expect(h.supervisor.records().at(-1)?.cancelReason).toBe('elapsed-budget');
        }
        await finish(h);
      }
  });

  test('a gate that returns a rejected promise denies and leaves no unhandled rejection', async () => {
    const unhandled: unknown[] = [];
    const listen = (reason: unknown) => unhandled.push(reason);
    process.on('unhandledRejection', listen);
    try {
      const { h } = workbookHost();
      const checkExecution = (() => Promise.reject(new Error('gate'))) as unknown as () => boolean;
      const opened = await open(h, { ...KEY, input: input(BYTES), checkExecution });
      expect(opened).toMatchObject({ ok: false, reason: 'execution-denied' });
      await open(h, { ...KEY, input: input(BYTES) });
      const data = await read(h, 1, query(1), { checkExecution });
      expect(data.out.ended[0]?.cause).toBe('cancelled');
      for (let i = 0; i < 3; i++) await new Promise((resolve) => setImmediate(resolve));
      expect(unhandled).toEqual([]);
      await finish(h);
    } finally {
      process.off('unhandledRejection', listen);
    }
  });

  test('a gate that returns a thenable denies; its own then observes the failure', async () => {
    for (const kind of ['thenable', 'then-throws'] as const) {
      const { h } = workbookHost();
      const handlers: unknown[] = [];
      const result =
        kind === 'thenable'
          ? { then: (_ok: unknown, fail: unknown) => void handlers.push(fail) }
          : Object.defineProperty({}, 'then', {
              get: () => {
                throw new Error('then');
              },
            });
      const checkExecution = (() => result) as unknown as () => boolean;
      const opened = await open(h, { ...KEY, input: input(BYTES), checkExecution });
      expect(opened).toMatchObject({ ok: false, reason: 'execution-denied' });
      expect(handlers.length).toBe(kind === 'thenable' ? 1 : 0);
      expect(typeof handlers[0]).toBe(kind === 'thenable' ? 'function' : 'undefined');
      await finish(h);
    }
  });
});
