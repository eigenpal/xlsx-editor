/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Reap and launch ordering of the executor (server-workbook-calculation, task 1.3). A clean reap
// releases only the quarantined slots that existed when it started. A launch never creates a
// worker while a reap lists the namespace.
import { describe, expect, test } from 'bun:test';
import type { ResidentWorker } from '../resident';
import { TEST_MODE_RESIDENT } from '../test-payload';
import { FAST, FakeWorld, makeExecutor, sleep, testConfig } from './fake-host';

async function opened(world = new FakeWorld()) {
  const ex = makeExecutor(world, testConfig({ ...FAST, maxWorkers: 2 }));
  const r = await ex.open();
  if (!r.ok) throw new Error(`open refused: ${r.reason}`);
  return { world, ex };
}

async function ready(w: ResidentWorker): Promise<ResidentWorker> {
  const r = await w.ready;
  if (!r.ok) throw new Error(`not ready: ${r.reason}`);
  return w;
}

function started(ex: Awaited<ReturnType<typeof opened>>['ex']): ResidentWorker {
  const r = ex.startResident({ mode: TEST_MODE_RESIDENT });
  if (!r.ok) throw new Error(`start refused: ${r.reason}`);
  return r.value;
}

function hold(): { promise: Promise<void>; release(): void } {
  let release!: () => void;
  const promise = new Promise<void>((r) => {
    release = r;
  });
  return { promise, release };
}

describe('reap and quarantine', () => {
  test('a clean reap confirms only the losses that existed when it started', async () => {
    const { world, ex } = await opened();
    const w1 = await ready(started(ex));
    const w2 = await ready(started(ex));
    world.faults.removeFails = true;
    expect((await w1.close()).cleanup).toBe('container-remains');
    expect(ex.snapshot().quarantinedSlots).toBe(1);

    // The reap starts with candidate worker 1 and keeps active worker 2, then waits.
    const gate = hold();
    world.faults.holdList = gate.promise;
    const reaping = ex.reap();
    await sleep(5);
    // Worker 2 is lost during the reap, and its cleanup fails too.
    expect((await w2.close()).cleanup).toBe('container-remains');
    expect(ex.snapshot().quarantinedSlots).toBe(2);
    world.faults.removeFails = false;
    world.faults.holdList = undefined;
    gate.release();
    expect(await reaping).toBe('clean');
    // Worker 1 is confirmed. Worker 2 was not in that reap: it still holds its slot.
    expect(ex.snapshot().quarantinedSlots).toBe(1);
    expect(ex.snapshot().slotsInUse).toBe(1);
    expect(world.containers.size).toBe(1);

    expect(await ex.reap()).toBe('clean');
    expect(ex.snapshot().quarantinedSlots).toBe(0);
    expect(world.containers.size).toBe(0);
    expect(await ex.close()).toBe('clean');
  });

  test('a reap that is not clean confirms nothing', async () => {
    const { world, ex } = await opened();
    const w1 = await ready(started(ex));
    world.faults.removeFails = true;
    await w1.close();
    expect(await ex.reap()).toBe('leftovers');
    expect(ex.snapshot().quarantinedSlots).toBe(1);
    world.faults.removeFails = false;
    expect(await ex.reap()).toBe('clean');
    expect(ex.snapshot().quarantinedSlots).toBe(0);
    await ex.close();
  });

  test('a launch waits for a running reap and its worker survives that reap', async () => {
    const { world, ex } = await opened();
    const gate = hold();
    world.faults.holdList = gate.promise;
    const reaping = ex.reap();
    await sleep(5);
    const w = started(ex);
    await sleep(20);
    // Nothing of the new worker exists while the reap lists the namespace.
    expect(world.hostCalls.filter((k) => k === 'start-slice' || k === 'create')).toEqual([]);
    expect(ex.snapshot().slotsInUse).toBe(1);
    world.faults.holdList = undefined;
    gate.release();
    expect(await reaping).toBe('clean');
    await ready(w);
    expect(w.state).toBe('idle');
    expect(world.containers.size).toBe(1);
    expect(await ex.reap()).toBe('clean');
    expect(w.state).toBe('idle');
    expect(world.containers.size).toBe(1);
    await ex.close();
  });

  test('a close during a waiting launch creates nothing', async () => {
    const { world, ex } = await opened();
    const gate = hold();
    world.faults.holdList = gate.promise;
    const reaping = ex.reap();
    await sleep(5);
    const w = started(ex);
    const closing = w.close();
    world.faults.holdList = undefined;
    gate.release();
    await reaping;
    const o = await closing;
    expect(o.kind).toBe('refused');
    expect(o.cleanup).toBe('verified');
    expect(world.hostCalls.filter((k) => k === 'start-slice' || k === 'create')).toEqual([]);
    expect(ex.snapshot().slotsInUse).toBe(0);
    await ex.close();
  });

  test('concurrent reaps run one at a time', async () => {
    const { world, ex } = await opened();
    const lists = (): number => world.hostCalls.filter((k) => k === 'list-containers').length;
    const base = lists();
    const gate = hold();
    world.faults.holdList = gate.promise;
    const first = ex.reap();
    const second = ex.reap();
    await sleep(10);
    // Only the first reap has started: one listing, held.
    expect(lists()).toBe(base + 1);
    world.faults.holdList = undefined;
    gate.release();
    expect(await first).toBe('clean');
    expect(await second).toBe('clean');
    // Each reap lists twice: act, then verify.
    expect(lists()).toBe(base + 4);
    await ex.close();
  });
});
