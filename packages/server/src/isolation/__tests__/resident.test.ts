/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Resident worker controls on a trusted in-memory host (server-workbook-calculation, task 1.3).
// Each control sets one outside reading or one fault and requires the exact operation status,
// kill, exit attribution and ledger charge.
import { describe, expect, test } from 'bun:test';
import type { ProfileLowering } from '../limits';
import { isExecutorProof } from '../proof';
import type { ResidentWorker } from '../resident';
import { COUNT_TARGET, TEST_MODE_RESIDENT } from '../test-payload';
import { FAST, FakeWorld, makeExecutor, sleep, testConfig } from './fake-host';

const cpuStat = (usec: number): string =>
  `usage_usec ${usec}\nuser_usec 0\nsystem_usec 0\nnr_periods 0\nnr_throttled 0\n`;

async function opened(profile: ProfileLowering = FAST, world = new FakeWorld()) {
  const ex = makeExecutor(world, testConfig(profile));
  const r = await ex.open();
  if (!r.ok) throw new Error(`open refused: ${r.reason}`);
  return { world, ex };
}

async function residentOf(ex: Awaited<ReturnType<typeof opened>>['ex']): Promise<ResidentWorker> {
  const r = ex.startResident({ mode: TEST_MODE_RESIDENT });
  if (!r.ok) throw new Error(`start refused: ${r.reason}`);
  const ready = await r.value.ready;
  if (!ready.ok) throw new Error(`not ready: ${ready.reason}`);
  return r.value;
}

async function waitFor(pred: () => boolean, ms = 2_000): Promise<void> {
  const end = Date.now() + ms;
  while (!pred()) {
    if (Date.now() > end) throw new Error('condition not met');
    await sleep(5);
  }
}

const withBudgets = (budgets: NonNullable<ProfileLowering['budgets']>): ProfileLowering => ({
  ...FAST,
  budgets: { ...FAST.budgets, ...budgets },
});

describe('a resident worker', () => {
  test('runs consecutive operations and reports outside readings', async () => {
    const { world, ex } = await opened();
    const w = await residentOf(ex);
    expect(w.state).toBe('idle');
    expect(w.record.pressure).toBe('none');
    expect(typeof w.record.memorySampleOrdinal).toBe('number');
    world.files.set(`${world.sliceDir(1)}/memory.current`, '5000\n');

    const a = await w.begin({ job: 11, attempt: 1 });
    if (!a.ok) throw new Error(a.reason);
    expect(w.state).toBe('busy');
    const ra = await a.value.settled;
    expect(ra.status).toBe('completed');
    expect(ra.result).toBe(COUNT_TARGET);
    expect(ra.phase).toBe('finishing');
    expect(ra.cpuMicros).toBe(0);
    expect(ra.heapReportedBytes).toBeNull();
    expect(w.state).toBe('idle');

    const b = await w.begin({ job: 15, attempt: 1 });
    if (!b.ok) throw new Error(b.reason);
    expect((await b.value.settled).result).toBe(15);

    const c = await w.begin({ job: 13, attempt: 1 });
    if (!c.ok) throw new Error(c.reason);
    expect((await c.value.settled).status).toBe('failed');

    await waitFor(() => w.record.sampledMemoryBytes === 5000);
    const rec = w.record;
    expect(rec.operations).toBe(3);
    expect(rec.statuses.completed).toBe(2);
    expect(rec.statuses.failed).toBe(1);
    expect(rec.heapReportedBytes).toBeNull();
    expect(rec.operation).toBeNull();
    const o = await w.close();
    expect(o.record.attribution).toBe('closed');
    expect(o.cleanup).toBe('verified');
    expect(ex.snapshot().slotsInUse).toBe(0);
    expect(await ex.close()).toBe('clean');
  });

  test('counts successful memory readings; a failed reading leaves the count', async () => {
    const { world, ex } = await opened();
    const w = await residentOf(ex);
    const current = `${world.sliceDir(1)}/memory.current`;
    world.files.set(current, '4096\n');
    await waitFor(() => w.record.memorySampleOrdinal >= 2 && w.record.sampledMemoryBytes === 4096);
    const first = w.record.memorySampleOrdinal;
    expect(Number.isSafeInteger(first)).toBe(true);

    // Unreadable readings: the old value stays, and so does the count, across fresh copies.
    world.files.set(current, 'garbage\n');
    await sleep(120);
    const held = w.record;
    await sleep(150);
    const again = w.record;
    expect(again).not.toBe(held);
    expect(again.sampledMemoryBytes).toBe(4096);
    expect(again.memorySampleOrdinal).toBe(held.memorySampleOrdinal);

    // A missing file is a failed reading too.
    world.files.delete(current);
    await sleep(150);
    expect(w.record.memorySampleOrdinal).toBe(held.memorySampleOrdinal);
    expect(w.state).toBe('idle');

    // Readings return: the count advances again, one per reading, and never goes back.
    world.files.set(current, '8192\n');
    await waitFor(() => w.record.sampledMemoryBytes === 8192);
    const resumed = w.record.memorySampleOrdinal;
    expect(resumed).toBeGreaterThan(held.memorySampleOrdinal);
    await waitFor(() => w.record.memorySampleOrdinal > resumed);
    const counts: number[] = [];
    for (let i = 0; i < 5; i++) {
      counts.push(w.record.memorySampleOrdinal);
      await sleep(30);
    }
    expect(counts).toEqual([...counts].sort((x, y) => x - y));
    const o = await w.close();
    expect(o.record.memorySampleOrdinal).toBeGreaterThanOrEqual(counts[4]);
    await ex.close();
  });

  test('keeps the worker heap report as a diagnostic only', async () => {
    const world = new FakeWorld();
    world.faults.heapBytes = 12_345;
    const { ex } = await opened(FAST, world);
    const w = await residentOf(ex);
    const r = await w.begin({ job: 15, attempt: 1 });
    if (!r.ok) throw new Error(r.reason);
    expect((await r.value.settled).heapReportedBytes).toBe(12_345);
    expect(w.record.heapReportedBytes).toBe(12_345);
    await ex.close();
  });

  test('refuses an impossible heap report as a protocol violation', async () => {
    const world = new FakeWorld();
    world.faults.heapBytes = 2 * 1024 * 1024 * 1024;
    const { ex } = await opened(FAST, world);
    const w = await residentOf(ex);
    const r = await w.begin({ job: 15, attempt: 1 });
    if (!r.ok) throw new Error(r.reason);
    const op = await r.value.settled;
    expect(op.status).toBe('worker-lost');
    expect(op.kill).toBe('protocol-violation');
    expect((await w.outcome).record.attribution).toBe('protocol-violation');
    await ex.close();
  });

  test('refuses an operation phase outside an operation', async () => {
    const world = new FakeWorld();
    // A mux control record `P4` while no operation runs.
    world.faults.stdoutAfterRelease = '\x01\x00\x00\x00\x02P4';
    const { ex } = await opened(FAST, world);
    const r = ex.startResident({ mode: TEST_MODE_RESIDENT });
    if (!r.ok) throw new Error(r.reason);
    const ready = await r.value.ready;
    expect(ready.ok).toBe(false);
    const o = await r.value.outcome;
    expect(o.record.attribution).toBe('protocol-violation');
    expect(o.cleanup).toBe('verified');
    await ex.close();
  });

  test('refuses begin unless idle, valid and newer', async () => {
    const { ex } = await opened();
    const r = ex.startResident({ mode: TEST_MODE_RESIDENT });
    if (!r.ok) throw new Error(r.reason);
    const w = r.value;
    const early = await w.begin({ job: 1, attempt: 1 });
    expect(!early.ok && early.reason).toBe('not-ready');
    expect((await w.ready).ok).toBe(true);
    for (const bad of [
      { job: 0, attempt: 1 },
      { job: 1, attempt: -1 },
      { job: 1.5, attempt: 1 },
      { job: 1, attempt: 1, cpuRemainingMicros: -1 },
      { job: 1, attempt: 1, elapsedRemainingMs: Number.NaN },
    ]) {
      const x = await w.begin(bad);
      expect(!x.ok && x.reason).toBe('job-invalid');
    }
    const spent = await w.begin({ job: 1, attempt: 1, cpuRemainingMicros: 0 });
    expect(!spent.ok && spent.reason).toBe('job-budget-spent');

    const a = await w.begin({ job: 12, attempt: 2 });
    if (!a.ok) throw new Error(a.reason);
    const busy = await w.begin({ job: 15, attempt: 1 });
    expect(!busy.ok && busy.reason).toBe('not-idle');
    expect(ex.forgetJob(12)).toBe(false);
    expect(a.value.cancel()).toBe(true);
    expect(a.value.cancel()).toBe(false);
    const ra = await a.value.settled;
    expect(ra.status).toBe('cancelled');
    expect(ra.cancelAckMs).not.toBeNull();
    const old = await w.begin({ job: 12, attempt: 2 });
    expect(!old.ok && old.reason).toBe('attempt-not-newer');
    const retry = await w.begin({ job: 12, attempt: 3 });
    if (!retry.ok) throw new Error(retry.reason);
    retry.value.cancel();
    await retry.value.settled;
    expect(ex.forgetJob(12)).toBe(true);
    const fresh = await w.begin({ job: 12, attempt: 1 });
    expect(fresh.ok).toBe(true);
    if (fresh.ok) fresh.value.cancel();
    await ex.close();
  });

  test('refuses the same job in flight on a second worker', async () => {
    const { ex } = await opened();
    const [w1, w2] = await Promise.all([residentOf(ex), residentOf(ex)]);
    const a = await w1.begin({ job: 22, attempt: 1 });
    if (!a.ok) throw new Error(a.reason);
    const b = await w2.begin({ job: 22, attempt: 2 });
    expect(!b.ok && b.reason).toBe('job-in-flight');
    const third = ex.startResident({ mode: TEST_MODE_RESIDENT });
    expect(!third.ok && third.reason).toBe('worker-slots-full');
    // Two workers stay responsive: the second one completes while the first waits.
    const c = await w2.begin({ job: 25, attempt: 1 });
    if (!c.ok) throw new Error(c.reason);
    expect((await c.value.settled).result).toBe(25);
    a.value.cancel();
    expect((await a.value.settled).status).toBe('cancelled');
    expect(await ex.close()).toBe('clean');
  });

  test('refuses a new job when the ledger is full', async () => {
    const { ex } = await opened({ ...FAST, jobLedger: 1 });
    const w = await residentOf(ex);
    const a = await w.begin({ job: 15, attempt: 1 });
    if (!a.ok) throw new Error(a.reason);
    await a.value.settled;
    const b = await w.begin({ job: 25, attempt: 1 });
    expect(!b.ok && b.reason).toBe('job-ledger-full');
    expect(ex.forgetJob(15)).toBe(true);
    const c = await w.begin({ job: 25, attempt: 1 });
    expect(c.ok).toBe(true);
    await ex.close();
  });
});

describe('resident budgets', () => {
  test('charge CPU across attempts and workers; the caller can only lower a budget', async () => {
    const { world, ex } = await opened(withBudgets({ cpuMicros: 1_000_000 }));
    const w = await residentOf(ex);
    const slice = world.sliceDir(1);
    world.files.set(`${slice}/cpu.stat`, cpuStat(100));

    const a = await w.begin({ job: 32, attempt: 1 });
    if (!a.ok) throw new Error(a.reason);
    world.files.set(`${slice}/cpu.stat`, cpuStat(600_100));
    await waitFor(() => w.record.operationCpuMicros === 600_000);
    a.value.cancel();
    const ra = await a.value.settled;
    expect(ra.cpuMicros).toBe(600_000);
    expect(ra.jobCpuMicros).toBe(600_000);

    const lowered = await w.begin({ job: 32, attempt: 2, cpuRemainingMicros: 100_000 });
    if (!lowered.ok) throw new Error(lowered.reason);
    lowered.value.cancel();
    expect((await lowered.value.settled).cpuBudgetMicros).toBe(100_000);

    const raised = await w.begin({ job: 32, attempt: 3, cpuRemainingMicros: 5_000_000 });
    if (!raised.ok) throw new Error(raised.reason);
    expect(raised.value.job).toBe(32);
    world.files.set(`${slice}/cpu.stat`, cpuStat(1_100_100));
    const rr = await raised.value.settled;
    expect(rr.cpuBudgetMicros).toBe(400_000);
    expect(rr.status).toBe('budget-exceeded');
    expect(rr.kill).toBe('cpu-budget');
    expect(rr.jobCpuMicros).toBeGreaterThanOrEqual(1_000_000);
    const o = await w.outcome;
    expect(o.record.attribution).toBe('cpu-budget');

    // A retry on another worker gets no budget back.
    const w2 = await residentOf(ex);
    const again = await w2.begin({ job: 32, attempt: 4 });
    expect(!again.ok && again.reason).toBe('job-budget-spent');
    await ex.close();
  });

  test('kills an operation past its lowered elapsed budget', async () => {
    const { ex } = await opened();
    const w = await residentOf(ex);
    const r = await w.begin({ job: 12, attempt: 1, elapsedRemainingMs: 100 });
    if (!r.ok) throw new Error(r.reason);
    const op = await r.value.settled;
    expect(op.status).toBe('budget-exceeded');
    expect(op.kill).toBe('elapsed-budget');
    expect(op.elapsedBudgetMs).toBe(100);
    expect((await w.outcome).record.attribution).toBe('elapsed-budget');
    await ex.close();
  });

  test('kills the worker when a cancellation is not acknowledged in time', async () => {
    const world = new FakeWorld();
    world.faults.dropControl = 'C';
    const { ex } = await opened(FAST, world);
    const w = await residentOf(ex);
    const r = await w.begin({ job: 12, attempt: 1 });
    if (!r.ok) throw new Error(r.reason);
    expect(r.value.cancel()).toBe(true);
    const op = await r.value.settled;
    expect(op.kill).toBe('cancel-timeout');
    expect(op.status).toBe('budget-exceeded');
    expect(op.cancelAckMs).toBeNull();
    await ex.close();
  });

  test('shuts an idle worker down after the idle limit', async () => {
    const { ex } = await opened(withBudgets({ residentIdleMs: 150 }));
    const w = await residentOf(ex);
    const o = await w.outcome;
    expect(o.record.attribution).toBe('idle-expired');
    expect(o.cleanup).toBe('verified');
    expect(ex.snapshot().slotsInUse).toBe(0);
    const late = await w.begin({ job: 15, attempt: 1 });
    expect(!late.ok && late.reason).toBe('ended');
    await ex.close();
  });

  test('advises a recycle near the lifetime ceiling, then shuts down when idle', async () => {
    const { ex } = await opened(withBudgets({ residentLifetimeMs: 500, residentIdleMs: 5_000 }));
    const w = await residentOf(ex);
    await waitFor(() => w.record.pressure === 'recycle-soon');
    expect(w.record.recycle).toBe('resident-lifetime');
    const o = await w.outcome;
    expect(o.record.attribution).toBe('resident-lifetime');
    await ex.close();
  });

  test('kills a busy worker at the lifetime ceiling; its operation is interrupted', async () => {
    const { ex } = await opened(withBudgets({ residentLifetimeMs: 400, residentIdleMs: 5_000 }));
    const w = await residentOf(ex);
    const r = await w.begin({ job: 12, attempt: 1 });
    if (!r.ok) throw new Error(r.reason);
    const op = await r.value.settled;
    expect(op.status).toBe('interrupted');
    expect(op.kill).toBe('resident-lifetime');
    expect((await w.outcome).record.attribution).toBe('resident-lifetime');
    await ex.close();
  });

  test('shuts an idle worker down at the resident CPU ceiling', async () => {
    const { world, ex } = await opened(withBudgets({ residentCpuMicros: 1_000_000 }));
    const w = await residentOf(ex);
    world.files.set(`${world.sliceDir(1)}/cpu.stat`, cpuStat(850_000));
    await waitFor(() => w.record.pressure === 'recycle-soon');
    expect(w.record.recycle).toBe('resident-cpu');
    world.files.set(`${world.sliceDir(1)}/cpu.stat`, cpuStat(1_000_000));
    expect((await w.outcome).record.attribution).toBe('resident-cpu');
    await ex.close();
  });
});

describe('resident exits', () => {
  test('close of a busy worker interrupts its operation and keeps the closed attribution', async () => {
    const { ex } = await opened();
    const w = await residentOf(ex);
    const ready = await w.ready;
    if (!ready.ok) throw new Error(ready.reason);
    expect(isExecutorProof(ready.value)).toBe(true);
    expect(isExecutorProof({ ...ready.value })).toBe(false);
    const r = await w.begin({ job: 12, attempt: 1 });
    if (!r.ok) throw new Error(r.reason);
    const o = await w.close();
    const op = await r.value.settled;
    expect(op.status).toBe('interrupted');
    expect(op.kill).toBe('closed');
    expect(o.record.attribution).toBe('closed');
    expect(isExecutorProof(ready.value)).toBe(false);
    await ex.close();
  });

  test('attributes memory only to an oom_kill event; pids events stay an observation', async () => {
    const { world, ex } = await opened();
    const w = await residentOf(ex);
    const slice = world.sliceDir(1);
    world.files.set(`${slice}/pids.events`, 'max 3\n');
    await waitFor(() => w.record.pidsMaxEvents === 3);
    const r = await w.begin({ job: 12, attempt: 1 });
    if (!r.ok) throw new Error(r.reason);
    // The worker dies without an oom_kill event: no cause is proven.
    for (const c of world.containers.values()) c.kill?.();
    const op = await r.value.settled;
    expect(op.status).toBe('worker-lost');
    const o = await w.outcome;
    expect(o.record.attribution).toBe('worker-lost');
    expect(o.record.pidsMaxEvents).toBe(3);
    expect(o.worker.pidsMaxEvents).toBe(3);

    const w2 = await residentOf(ex);
    const r2 = await w2.begin({ job: 22, attempt: 1 });
    if (!r2.ok) throw new Error(r2.reason);
    world.files.set(
      `${world.sliceDir(2)}/memory.events`,
      'low 0\nhigh 0\nmax 4\noom 1\noom_kill 1\noom_group_kill 1\n'
    );
    for (const c of world.containers.values()) c.kill?.();
    expect((await r2.value.settled).status).toBe('memory-limit');
    expect((await w2.outcome).record.attribution).toBe('memory-limit');
    await ex.close();
  });

  test('stops the worker by force when no kill write succeeds', async () => {
    const world = new FakeWorld();
    world.faults.killWriteFails = true;
    const { ex } = await opened(FAST, world);
    const w = await residentOf(ex);
    const r = await w.begin({ job: 12, attempt: 1, elapsedRemainingMs: 100 });
    if (!r.ok) throw new Error(r.reason);
    const op = await r.value.settled;
    expect(op.status).toBe('budget-exceeded');
    expect(op.kill).toBe('elapsed-budget');
    const o = await w.outcome;
    expect(o.cleanup).toBe('verified');
    expect(world.containers.size).toBe(0);
    expect(ex.snapshot().killWriteFailures).toBeGreaterThanOrEqual(1);
    await ex.close();
  });

  test('an unverified cleanup holds the slot until a clean reap', async () => {
    const world = new FakeWorld();
    const { ex } = await opened({ ...FAST, maxWorkers: 1 }, world);
    const w = await residentOf(ex);
    world.faults.removeFails = true;
    const o = await w.close();
    expect(o.cleanup).toBe('container-remains');
    expect(ex.snapshot().quarantinedSlots).toBe(1);
    const blocked = ex.startResident({ mode: TEST_MODE_RESIDENT });
    expect(!blocked.ok && blocked.reason).toBe('worker-slots-full');
    expect(await ex.reap()).not.toBe('clean');
    expect(ex.snapshot().quarantinedSlots).toBe(1);
    world.faults.removeFails = false;
    expect(await ex.reap()).toBe('clean');
    expect(ex.snapshot().quarantinedSlots).toBe(0);
    const next = ex.startResident({ mode: TEST_MODE_RESIDENT });
    expect(next.ok).toBe(true);
    await ex.close();
  });
});
