/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Worker open diagnostics at operation boundaries (server-workbook-calculation, task 2.2, and
// diagnostics.md, "Worker open": page faults and peak memory) on a trusted in-memory host. Each
// control sets one outside reading and requires the exact boundary fields. ECMA-376 is silent on
// process resources; design section 6 makes these readings project decisions.
import { describe, expect, test } from 'bun:test';
import { CgroupReader, type CgroupFs, MAX_CGROUP_FILE_BYTES, type ReadOutcome } from '../cgroup';
import type { ResidentWorker } from '../resident';
import { TEST_MODE_RESIDENT } from '../test-payload';
import { FAST, FakeWorld, makeExecutor, memoryStat, sleep, testConfig } from './fake-host';

const DIR = '/sys/fs/cgroup/test.slice';

/** A reader over one in-memory group directory. */
function readerOf(files: Record<string, string>): CgroupReader {
  const fs: CgroupFs = {
    read: async (path: string, maxBytes: number): Promise<ReadOutcome> => {
      const text = files[path.slice(DIR.length + 1)];
      if (text === undefined) return { kind: 'missing' };
      return text.length > maxBytes ? { kind: 'too-large' } : { kind: 'text', text };
    },
    write: async () => false,
    exists: async () => true,
  };
  return new CgroupReader(fs);
}

async function residentIn(world = new FakeWorld()) {
  const ex = makeExecutor(world, testConfig(FAST));
  const opened = await ex.open();
  if (!opened.ok) throw new Error(`open refused: ${opened.reason}`);
  const r = ex.startResident({ mode: TEST_MODE_RESIDENT });
  if (!r.ok) throw new Error(`start refused: ${r.reason}`);
  const ready = await r.value.ready;
  if (!ready.ok) throw new Error(`not ready: ${ready.reason}`);
  return { world, ex, w: r.value, slice: world.sliceDir(1) };
}

async function waitFor(pred: () => boolean, ms = 2_000): Promise<void> {
  const end = Date.now() + ms;
  while (!pred()) {
    if (Date.now() > end) throw new Error('condition not met');
    await sleep(5);
  }
}

/** Begin an operation that waits for its cancellation (job ordinal modulo 10 is 2). */
/** Begin an evidence operation that asks for boundary diagnostics. */
async function waiting(w: ResidentWorker, job: number) {
  const r = await w.begin({ job, attempt: 1, boundaryDiagnostics: true });
  if (!r.ok) throw new Error(r.reason);
  return r.value;
}

describe('the memory.stat fault reading', () => {
  test('keeps only the two fault counters of a well-formed file', async () => {
    const r = readerOf({ 'memory.stat': memoryStat(1234, 56) });
    expect(await r.memoryFaults(DIR)).toEqual({ faults: 1234, majorFaults: 56 });
  });

  test('is unavailable for a missing, partial, malformed or large file', async () => {
    const big = `${'anon 0\n'.repeat(Math.ceil(MAX_CGROUP_FILE_BYTES / 7))}${memoryStat(1, 1)}`;
    for (const text of [
      undefined,
      'anon 0\npgfault 5\n',
      'anon 0\npgmajfault 5\n',
      `${memoryStat(5, 1)}pgfault x\n`,
      `${memoryStat(5, 1)}bad line here\n`,
      memoryStat(5, 1).replace('pgfault 5', `pgfault ${'9'.repeat(20)}`),
      big,
    ]) {
      const r = readerOf(text === undefined ? {} : { 'memory.stat': text });
      expect(await r.memoryFaults(DIR)).toBeNull();
    }
  });

  test('reads memory.peak alone, as a strict counter', async () => {
    expect(await readerOf({ 'memory.peak': '4096\n' }).memoryPeak(DIR)).toBe(4096);
    expect(await readerOf({ 'memory.peak': 'max\n' }).memoryPeak(DIR)).toBeNull();
    expect(await readerOf({}).memoryPeak(DIR)).toBeNull();
  });
});

describe('boundary diagnostics of a resident operation', () => {
  test('record the exact peaks and the fault growth between begin and end', async () => {
    const { world, ex, w, slice } = await residentIn();
    world.files.set(`${slice}/memory.peak`, '1000\n');
    world.files.set(`${slice}/memory.stat`, memoryStat(10, 1));
    const op = await waiting(w, 12);
    world.files.set(`${slice}/memory.peak`, '5000\n');
    world.files.set(`${slice}/memory.stat`, memoryStat(110, 4));
    op.cancel();
    const r = await op.settled;
    expect(r.status).toBe('cancelled');
    expect(r.memoryPeakAtBeginBytes).toBe(1000);
    expect(r.memoryPeakAtEndBytes).toBe(5000);
    expect(r.pageFaults).toBe(100);
    expect(r.majorPageFaults).toBe(3);
    expect(w.record.last).toBe(r);
    expect(w.record.workerMemoryPeakBytes).toBeGreaterThanOrEqual(5000);

    // A second operation that does not raise the high-water: equal peaks, its own fault growth.
    const next = await waiting(w, 22);
    world.files.set(`${slice}/memory.stat`, memoryStat(150, 4));
    next.cancel();
    const r2 = await next.settled;
    expect(r2.memoryPeakAtBeginBytes).toBe(5000);
    expect(r2.memoryPeakAtEndBytes).toBe(5000);
    expect(r2.pageFaults).toBe(40);
    expect(r2.majorPageFaults).toBe(0);
    await w.close();
    expect(await ex.close()).toBe('clean');
  });

  test('read memory.stat only at the two boundaries, never on a tick', async () => {
    const { world, ex, w, slice } = await residentIn();
    // A live worker group never holds zero bytes: a zero reading is missed for an operation.
    world.files.set(`${slice}/memory.current`, '4096\n');
    const before = w.record.memorySampleOrdinal;
    await waitFor(() => w.record.memorySampleOrdinal >= before + 3);
    expect(world.memoryStatReads).toBe(0);
    const op = await waiting(w, 32);
    expect(world.memoryStatReads).toBe(1);
    const ticks = w.record.memorySampleOrdinal;
    await waitFor(() => w.record.memorySampleOrdinal >= ticks + 2);
    expect(world.memoryStatReads).toBe(1);
    op.cancel();
    const result = await op.settled;
    expect(result.memorySampleCount).toBeGreaterThanOrEqual(2);
    expect(world.memoryStatReads).toBe(2);
    await w.close();
    await ex.close();
  });

  test('a missed memory reading differs from an operation between watchdog samples', async () => {
    const { world, ex, w, slice } = await residentIn();
    try {
      const current = `${slice}/memory.current`;
      const peak = `${slice}/memory.peak`;
      world.files.set(current, '1024\n');
      world.files.set(peak, '2048\n');
      const op = await waiting(w, 42);
      const before = w.record.memorySampleOrdinal;
      await waitFor(() => w.record.memorySampleOrdinal > before);
      // A change in the outside peak proves that a tick ran while current was unavailable.
      world.files.delete(current);
      world.files.set(peak, '4096\n');
      await waitFor(() => w.record.workerMemoryPeakBytes === 4096);
      world.files.set(current, '3072\n');
      await waitFor(() => w.record.sampledMemoryBytes === 3072);
      op.cancel();
      const mixed = await op.settled;
      expect(mixed.memoryPeakSampledBytes).toBe(3072);
      expect(mixed.memorySampleCount).toBeNull();

      const next = await waiting(w, 52);
      const ticks = w.record.memorySampleOrdinal;
      await waitFor(() => w.record.memorySampleOrdinal > ticks);
      next.cancel();
      expect((await next.settled).memorySampleCount).toBeGreaterThan(0);
    } finally {
      await w.close();
      await ex.close();
    }
  });

  test('never refuse or fail an operation for an unavailable diagnostic', async () => {
    const { world, ex, w, slice } = await residentIn();
    world.files.delete(`${slice}/memory.stat`);
    world.files.set(`${slice}/memory.peak`, 'garbage\n');
    const op = await waiting(w, 42);
    world.files.set(`${slice}/memory.stat`, memoryStat(7, 0));
    world.files.set(`${slice}/memory.peak`, '2048\n');
    op.cancel();
    const r = await op.settled;
    expect(r.status).toBe('cancelled');
    expect(r.memoryPeakAtBeginBytes).toBeNull();
    expect(r.memoryPeakAtEndBytes).toBe(2048);
    expect(r.pageFaults).toBeNull();
    expect(r.majorPageFaults).toBeNull();

    // Readable at begin, malformed at end.
    const again = await waiting(w, 52);
    world.files.set(`${slice}/memory.stat`, 'pgfault 9\nbroken\n');
    again.cancel();
    const r2 = await again.settled;
    expect(r2.status).toBe('cancelled');
    expect(r2.pageFaults).toBeNull();
    expect(r2.majorPageFaults).toBeNull();
    expect(w.state).toBe('idle');
    await w.close();
    await ex.close();
  });

  test('report a counter that went down as unavailable, each counter on its own', async () => {
    const { world, ex, w, slice } = await residentIn();
    world.files.set(`${slice}/memory.stat`, memoryStat(500, 9));
    const op = await waiting(w, 62);
    world.files.set(`${slice}/memory.stat`, memoryStat(400, 12));
    op.cancel();
    const r = await op.settled;
    expect(r.pageFaults).toBeNull();
    expect(r.majorPageFaults).toBe(3);
    await w.close();
    await ex.close();
  });

  test('keep the CPU baseline as the only refusal at begin', async () => {
    const { world, ex, w, slice } = await residentIn();
    world.files.delete(`${slice}/cpu.stat`);
    const r = await w.begin({ job: 72, attempt: 1 });
    expect(!r.ok && r.reason).toBe('reading-unavailable');
    expect(w.state).toBe('idle');
    await w.close();
    await ex.close();
  });

  test('keep the exit peak of a lost worker, and mark its fault counts unavailable', async () => {
    const { world, ex, w, slice } = await residentIn();
    world.files.set(`${slice}/memory.peak`, '3000\n');
    const op = await waiting(w, 82);
    world.files.set(`${slice}/memory.peak`, '7000\n');
    world.files.set(`${slice}/memory.stat`, memoryStat(900, 30));
    for (const c of world.containers.values()) c.kill?.();
    const r = await op.settled;
    expect(r.status).toBe('worker-lost');
    expect(r.memoryPeakAtBeginBytes).toBe(3000);
    expect(r.memoryPeakAtEndBytes).toBe(7000);
    expect(r.pageFaults).toBeNull();
    expect(r.majorPageFaults).toBeNull();
    // One read at begin; none at exit.
    expect(world.memoryStatReads).toBe(1);
    await w.outcome;
    await ex.close();
  });

  test('stay off an ordinary operation, which reads only the CPU counter', async () => {
    const { world, ex, w, slice } = await residentIn();
    world.files.set(`${slice}/memory.peak`, '1000\n');
    const before = world.memoryStatReads;
    const r = await w.begin({ job: 92, attempt: 1 });
    if (!r.ok) throw new Error(r.reason);
    world.files.set(`${slice}/memory.peak`, '5000\n');
    r.value.cancel();
    const rec = await r.value.settled;
    expect(rec.status).toBe('cancelled');
    for (const key of [
      'memoryPeakAtBeginBytes',
      'memoryPeakAtEndBytes',
      'pageFaults',
      'majorPageFaults',
    ])
      expect(key in rec).toBe(false);
    expect(world.memoryStatReads).toBe(before);
    for (const flag of [1, 'yes', null])
      expect(
        await w.begin({ job: 102, attempt: 1, boundaryDiagnostics: flag as unknown as boolean })
      ).toEqual({ ok: false, reason: 'job-invalid' });
    await w.close();
    await ex.close();
  });
});
