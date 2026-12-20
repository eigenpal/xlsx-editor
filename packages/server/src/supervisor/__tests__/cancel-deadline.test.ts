/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The cancellation acknowledgement deadline has three timers: admission, transport and the
// executor watchdog. Whatever timer fires first, a cancellation without its acknowledgement ends
// with the executor's `cancel-timeout` kill, never with a requested close. A requested close stays
// `closed`. In process, with generated payloads and the manual clock.
import { describe, expect, test } from 'bun:test';
import type { SupervisorEvent } from '../telemetry';
import { TINY, harness } from './fakes';
import { A, activate, calc, wait } from './scenarios';

/** The worker ignores its signal: it never acknowledges a cancellation. */
const stuck = { compute: () => new Promise<number>(() => undefined) };

type Retired = Extract<SupervisorEvent, { kind: 'worker-retired' }>;
const retired = (events: readonly SupervisorEvent[]): Retired[] =>
  events.filter((e): e is Retired => e.kind === 'worker-retired');

async function cancelStuck(
  limits = TINY,
  setup: (h: ReturnType<typeof harness>) => void = () => {}
) {
  const h = harness(stuck, { limits });
  setup(h);
  await activate(h);
  const job = calc(h, 1);
  await h.advance(100);
  expect(h.supervisor.cancel(A.session, 1)).toBe(true);
  return { h, out: job.out };
}

describe('the cancellation acknowledgement deadline', () => {
  test('admission first, with a late executor timer: the executor kills, no close', async () => {
    const { h, out } = await cancelStuck(TINY, (x) => {
      // The executor timer fires 15 ms after its deadline, as observed on a loaded host.
      x.exec.watchdogLateMs = 15;
    });
    await h.advance(400);
    const w = h.exec.workers[0];
    expect(w.attribution).toBe('cancel-timeout');
    expect(h.exec.closes).toBe(0);
    expect(out.ended[0]?.cause).toBe('terminated');
    expect(retired(h.events)).toMatchObject([
      { cause: 'terminate', attribution: 'cancel-timeout' },
    ]);
  });

  test('admission first, with a later executor deadline: the supervisor waits for it', async () => {
    const { h, out } = await cancelStuck(TINY, (x) => {
      x.exec.cancelAckMs = 320;
    });
    // Past the admission and transport deadlines, before the executor's.
    await h.advance(300);
    const w = h.exec.workers[0];
    expect(w.state).toBe('busy');
    expect(h.exec.closes).toBe(0);
    expect(h.exec.enforced).toBeGreaterThan(0);
    await h.advance(100);
    expect(w.attribution).toBe('cancel-timeout');
    expect(h.exec.closes).toBe(0);
    expect(out.ended[0]?.cause).toBe('terminated');
    expect(retired(h.events)[0]?.attribution).toBe('cancel-timeout');
  });

  test('transport first: the closed link waits for the executor kill', async () => {
    const limits = { ...TINY, transport: { ...TINY.transport, cancelAckMs: 100 } };
    const { h, out } = await cancelStuck(limits, (x) => {
      x.exec.cancelAckMs = 320;
    });
    await h.advance(150);
    const w = h.exec.workers[0];
    expect(w.state).toBe('busy');
    expect(h.exec.closes).toBe(0);
    await h.advance(300);
    expect(w.attribution).toBe('cancel-timeout');
    expect(h.exec.closes).toBe(0);
    expect(['terminated', 'lost']).toContain(out.ended[0]?.cause ?? '');
    expect(retired(h.events)[0]?.attribution).toBe('cancel-timeout');
  });

  test('the executor first: its kill ends the worker as a cancellation timeout', async () => {
    const { h, out } = await cancelStuck(TINY, (x) => {
      x.exec.cancelAckMs = 200;
    });
    await h.advance(400);
    expect(h.exec.workers[0].attribution).toBe('cancel-timeout');
    expect(h.exec.closes).toBe(0);
    expect(['terminated', 'lost']).toContain(out.ended[0]?.cause ?? '');
  });

  test('an acknowledged cancellation kills and closes nothing', async () => {
    const h = harness({ compute: wait });
    await activate(h);
    const { out } = calc(h, 1);
    await h.advance(100);
    h.supervisor.cancel(A.session, 1);
    await h.advance(400);
    expect(out.ended[0]?.cause).toBe('cancelled');
    expect(h.exec.workers[0].state).toBe('idle');
    expect(h.exec.workers[0].attribution).toBeNull();
    expect(h.exec.closes).toBe(0);
  });

  test('a requested close of a busy worker stays closed', async () => {
    const h = harness(stuck);
    await activate(h);
    calc(h, 1);
    await h.advance(100);
    const report = h.supervisor.close();
    await h.advance(100);
    // Shutdown cancels the job first: the executor deadline still decides that cancellation.
    await h.advance(400);
    await report;
    expect(h.exec.workers[0].attribution).toBe('cancel-timeout');

    const idle = harness(stuck);
    await activate(idle);
    const closing = idle.supervisor.close();
    await idle.advance(100);
    await closing;
    expect(idle.exec.workers[0].attribution).toBe('closed');
    expect(retired(idle.events)[0]?.attribution).toBe('closed');
  });
});
