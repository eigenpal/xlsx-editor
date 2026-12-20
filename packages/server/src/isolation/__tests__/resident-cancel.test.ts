/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// `ResidentWorker.enforceCancel` on a trusted in-memory host. The owner's cancellation deadline
// can pass before the watchdog timer fires. The resident then kills with `cancel-timeout` only
// for its own cancellation past its own deadline, and a requested close stays `closed`.
import { describe, expect, test } from 'bun:test';
import { LinuxExecutor } from '../executor';
import { nodeClock, nodeScheduler } from '../node-host';
import { TEST_MODE_RESIDENT } from '../test-payload';
import { SAMPLE_INTERVAL_MS, type Scheduler } from '../watchdog';
import { FAST, FakeWorld, sleep, testConfig } from './fake-host';

const CANCEL_ACK_MS = FAST.budgets?.cancelAckMs ?? 0;

/** Holds the watchdog timers while `on`, as a loaded host delays them. Others run at once. */
function lateTimers() {
  const held: (() => void)[] = [];
  const state = { on: false };
  const scheduler: Scheduler = {
    after(ms, fn) {
      if (state.on && (ms === SAMPLE_INTERVAL_MS || ms === CANCEL_ACK_MS)) {
        held.push(fn);
        return { cancel: () => undefined };
      }
      return nodeScheduler.after(ms, fn);
    },
  };
  return { scheduler, state, held };
}

async function residentWith(world: FakeWorld, scheduler: Scheduler) {
  const ex = new LinuxExecutor(testConfig(FAST), {
    host: world.host(),
    cgroupFs: world.cgroupFs(),
    files: world.staging(),
    clock: nodeClock,
    scheduler,
    arch: 'x64',
  });
  const opened = await ex.open();
  if (!opened.ok) throw new Error(`open refused: ${opened.reason}`);
  const r = ex.startResident({ mode: TEST_MODE_RESIDENT });
  if (!r.ok) throw new Error(`start refused: ${r.reason}`);
  const ready = await r.value.ready;
  if (!ready.ok) throw new Error(`not ready: ${ready.reason}`);
  return { ex, w: r.value };
}

describe('enforceCancel', () => {
  test('is none without a cancellation, idle or busy', async () => {
    const timers = lateTimers();
    const { ex, w } = await residentWith(new FakeWorld(), timers.scheduler);
    expect(w.enforceCancel()).toBe('none');
    const r = await w.begin({ job: 12, attempt: 1 });
    if (!r.ok) throw new Error(r.reason);
    expect(w.enforceCancel()).toBe('none');
    expect(w.state).toBe('busy');
    await ex.close();
  });

  test('waits before its deadline, then kills with cancel-timeout for a late timer', async () => {
    const world = new FakeWorld();
    world.faults.dropControl = 'C';
    const timers = lateTimers();
    const { ex, w } = await residentWith(world, timers.scheduler);
    timers.state.on = true;
    const r = await w.begin({ job: 12, attempt: 1 });
    if (!r.ok) throw new Error(r.reason);
    expect(r.value.cancel()).toBe(true);
    expect(w.enforceCancel()).toBe('pending');
    expect(w.state).toBe('busy');
    await sleep(CANCEL_ACK_MS + 20);
    // The watchdog timer has not fired: the owner's call applies the passed deadline.
    expect(timers.held.length).toBeGreaterThan(0);
    expect(w.enforceCancel()).toBe('stopping');
    const op = await r.value.settled;
    expect(op.kill).toBe('cancel-timeout');
    expect(op.status).toBe('budget-exceeded');
    expect((await w.outcome).record.attribution).toBe('cancel-timeout');
    expect(w.enforceCancel()).toBe('stopping');
    await ex.close();
  });

  test('a requested close while a cancellation waits stays closed', async () => {
    const world = new FakeWorld();
    world.faults.dropControl = 'C';
    const timers = lateTimers();
    const { ex, w } = await residentWith(world, timers.scheduler);
    timers.state.on = true;
    const r = await w.begin({ job: 12, attempt: 1 });
    if (!r.ok) throw new Error(r.reason);
    expect(r.value.cancel()).toBe(true);
    expect(w.enforceCancel()).toBe('pending');
    const o = await w.close();
    expect(o.record.attribution).toBe('closed');
    expect((await r.value.settled).status).toBe('interrupted');
    await ex.close();
  });

  test('is none after an acknowledged cancellation', async () => {
    const timers = lateTimers();
    const { ex, w } = await residentWith(new FakeWorld(), timers.scheduler);
    const r = await w.begin({ job: 12, attempt: 1 });
    if (!r.ok) throw new Error(r.reason);
    expect(r.value.cancel()).toBe(true);
    expect((await r.value.settled).status).toBe('cancelled');
    expect(w.enforceCancel()).toBe('none');
    expect(w.state).toBe('idle');
    await ex.close();
  });
});
