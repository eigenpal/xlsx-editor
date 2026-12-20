/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Watchdog memory readings across operation transitions (server-workbook-calculation, task 2.2,
// and diagnostics.md, "Worker open": peak memory) on a trusted in-memory host. The sampler
// timer runs by hand and one outside read at a time can be held, so each control places a
// reading exactly before, inside or across an operation. ECMA-376 is silent on process
// resources; design section 6 makes these readings project decisions.
import { describe, expect, test } from 'bun:test';
import type { CgroupFs } from '../cgroup';
import { LinuxExecutor } from '../executor';
import type { PayloadControl } from '../gate';
import { nodeClock, nodeScheduler } from '../node-host';
import type { OperationRecord, OperationScope, ResidentWorker } from '../resident';
import { TEST_MODE_RESIDENT } from '../test-payload';
import { SAMPLE_INTERVAL_MS, type Scheduler } from '../watchdog';
import { FAST, FakeWorld, sleep, testConfig } from './fake-host';

interface Hold {
  readonly started: Promise<void>;
  release(): void;
}

async function waitFor(pred: () => boolean, ms = 2_000): Promise<void> {
  const end = Date.now() + ms;
  while (!pred()) {
    if (Date.now() > end) throw new Error('condition not met');
    await sleep(2);
  }
}

/**
 * A resident worker whose sampler timer fires only by hand: every timer of one sample interval is
 * manual. Each operation of the payload waits until the test finishes it.
 */
async function harness() {
  const world = new FakeWorld();
  const slice = world.sliceDir(1);
  const base = world.cgroupFs();
  const holds = new Map<string, { started: () => void; released: Promise<void> }>();
  /** Completed reads of each file of the worker group. */
  const done = new Map<string, number>();
  const cgroupFs: CgroupFs = {
    ...base,
    async read(path, maxBytes) {
      const value = await base.read(path, maxBytes);
      const name = path.slice(path.lastIndexOf('/') + 1);
      const hold = path.startsWith(`${slice}/`) ? holds.get(name) : undefined;
      if (hold !== undefined) {
        holds.delete(name);
        hold.started();
        await hold.released;
      }
      if (path.startsWith(`${slice}/`)) done.set(name, (done.get(name) ?? 0) + 1);
      return value;
    },
  };
  const timers: { fn: () => void; live: boolean }[] = [];
  const scheduler: Scheduler = {
    after(ms, fn) {
      if (ms !== SAMPLE_INTERVAL_MS) return nodeScheduler.after(ms, fn);
      const t = { fn, live: true };
      timers.push(t);
      return {
        cancel() {
          t.live = false;
        },
      };
    },
  };
  const finishers: (() => void)[] = [];
  world.faults.payload = {
    async run(control: PayloadControl): Promise<number> {
      control.operations(() => new Promise<number>((resolve) => finishers.push(() => resolve(7))));
      await new Promise<void>((resolve) => {
        if (control.signal.aborted) return resolve();
        control.signal.addEventListener('abort', () => resolve(), { once: true });
      });
      return 0;
    },
  };
  const ex = new LinuxExecutor(testConfig(FAST), {
    host: world.host(),
    cgroupFs,
    files: world.staging(),
    clock: nodeClock,
    scheduler,
    arch: 'x64',
  });
  const opened = await ex.open();
  if (!opened.ok) throw new Error(`open refused: ${opened.reason}`);
  const started = ex.startResident({ mode: TEST_MODE_RESIDENT });
  if (!started.ok) throw new Error(`start refused: ${started.reason}`);
  const w: ResidentWorker = started.value;
  const ready = await w.ready;
  if (!ready.ok) throw new Error(`not ready: ${ready.reason}`);
  const current = `${slice}/memory.current`;
  world.files.set(current, '12345\n');

  const live = () => timers.filter((t) => t.live);
  const reads = () => done.get('memory.current') ?? 0;
  return {
    world,
    ex,
    w,
    current,
    /** Hold the next read of one file of the worker group until released. */
    hold(name: string): Hold {
      let started!: () => void;
      let release!: () => void;
      const s = new Promise<void>((r) => {
        started = r;
      });
      const released = new Promise<void>((r) => {
        release = r;
      });
      holds.set(name, { started, released });
      return { started: s, release };
    },
    /** Fire the oldest pending timer of one sample interval. */
    fire(): void {
      const t = live()[0];
      if (t === undefined) throw new Error('no timer');
      t.live = false;
      t.fn();
    },
    pendingTimers: () => live().length,
    /** Completed `memory.current` reads. */
    reads,
    /** Wait until more than `n` memory reads completed and their hooks ran. */
    async arrived(n: number): Promise<void> {
      await waitFor(() => reads() > n);
      await sleep(2);
    },
    /** One whole sample: fire the sampler and wait until its memory reading arrived. */
    async sample(): Promise<void> {
      await waitFor(() => live().length === 1);
      const n = reads();
      this.fire();
      await waitFor(() => live().length === 1);
      await this.arrived(n);
    },
    async begin(
      job: number,
      elapsedRemainingMs?: number,
      boundaryDiagnostics?: boolean
    ): Promise<OperationScope> {
      const r = await w.begin({ job, attempt: 1, elapsedRemainingMs, boundaryDiagnostics });
      if (!r.ok) throw new Error(r.reason);
      return r.value;
    },
    /** Let the oldest waiting operation of the payload finish. */
    async finish(): Promise<void> {
      await waitFor(() => finishers.length > 0);
      finishers.shift()?.();
    },
    async close(): Promise<void> {
      await w.close();
      expect(await ex.close()).toBe('clean');
    },
  };
}

type H = Awaited<ReturnType<typeof harness>>;

/** Settles within the wait, or reports that the operation is still open. */
async function settledSoon(op: OperationScope, ms = 30): Promise<OperationRecord | 'open'> {
  return Promise.race([op.settled, sleep(ms).then(() => 'open' as const)]);
}

describe('memory readings across operation transitions', () => {
  test('a reading that starts while idle never counts in the next operation', async () => {
    for (const value of ['12345\n', null]) {
      const h: H = await harness();
      try {
        if (value === null) h.world.files.delete(h.current);
        const ordinal = h.w.record.memorySampleOrdinal;
        const held = h.hold('memory.current');
        await waitFor(() => h.pendingTimers() === 1);
        h.fire();
        await held.started;
        const op = await h.begin(11);
        const n = h.reads();
        held.release();
        await h.arrived(n);
        // The worker values take the reading as before; the operation does not.
        expect(h.w.record.memorySampleOrdinal).toBe(value === null ? ordinal : ordinal + 1);
        await h.finish();
        const r = await op.settled;
        expect(r.status).toBe('completed');
        expect(r.memorySampleCount).toBe(0);
        expect(r.memoryPeakSampledBytes).toBeNull();
      } finally {
        await h.close();
      }
    }
  });

  test('a delayed pids reading never moves a memory reading to the next operation', async () => {
    const h = await harness();
    try {
      const a = await h.begin(11);
      const pids = h.hold('pids.events');
      await waitFor(() => h.pendingTimers() === 1);
      const n = h.reads();
      h.fire();
      await pids.started;
      await h.arrived(n);
      await h.finish();
      const ra = await a.settled;
      expect(ra.memorySampleCount).toBe(1);
      expect(ra.memoryPeakSampledBytes).toBe(12345);

      const b = await h.begin(12);
      h.world.files.set(h.current, '20000\n');
      pids.release();
      await waitFor(() => h.pendingTimers() === 1);
      await h.finish();
      const rb = await b.settled;
      expect(rb.memorySampleCount).toBe(0);
      expect(rb.memoryPeakSampledBytes).toBeNull();
    } finally {
      await h.close();
    }
  });

  test('a reading that arrives before settlement counts once for its operation', async () => {
    const cases: [string | null, number | null, number][] = [
      ['16384\n', 1, 16384],
      [null, null, 12345],
      ['0\n', null, 12345],
    ];
    for (const [value, count, peak] of cases) {
      const h = await harness();
      try {
        const op = await h.begin(11);
        await h.sample();
        if (value === null) h.world.files.delete(h.current);
        else h.world.files.set(h.current, value);
        const held = h.hold('memory.current');
        h.fire();
        await held.started;
        // Hold the end CPU reading, so the operation is still open when the reading arrives.
        const boundary = h.hold('cpu.stat');
        await h.finish();
        await boundary.started;
        const n = h.reads();
        held.release();
        await h.arrived(n);
        boundary.release();
        const r = await op.settled;
        expect(r.status).toBe('completed');
        // The first reading counted 1; the held one adds 1, or marks the count missed.
        expect(r.memorySampleCount).toBe(count === null ? null : count + 1);
        expect(r.memoryPeakSampledBytes).toBe(peak);
      } finally {
        await h.close();
      }
    }
  });

  test('settlement never waits: a reading still in flight is missed at once', async () => {
    const h = await harness();
    try {
      const a = await h.begin(11);
      await h.sample();
      const held = h.hold('memory.current');
      h.fire();
      await held.started;
      await h.finish();
      const ra = await settledSoon(a);
      if (ra === 'open') throw new Error('settlement waited for a reading');
      expect(ra.memorySampleCount).toBeNull();
      expect(ra.memoryPeakSampledBytes).toBe(12345);

      // The late reading reaches the worker values, never the next operation.
      const b = await h.begin(12);
      h.world.files.set(h.current, '20000\n');
      const n = h.reads();
      held.release();
      await h.arrived(n);
      expect(h.w.record.sampledMemoryBytes).toBe(12345);
      await h.finish();
      const rb = await b.settled;
      expect(rb.memorySampleCount).toBe(0);
      expect(rb.memoryPeakSampledBytes).toBeNull();
    } finally {
      await h.close();
    }
  });

  test('a worker that ends while its reading is in flight marks the reading missed', async () => {
    const h = await harness();
    const op = await h.begin(11);
    const held = h.hold('memory.current');
    await waitFor(() => h.pendingTimers() === 1);
    h.fire();
    await held.started;
    const closing = h.w.close();
    const r = await op.settled;
    expect(r.memorySampleCount).toBeNull();
    held.release();
    expect((await closing).record.attribution).toBe('closed');
    expect(await h.ex.close()).toBe('clean');
  });

  test('a zero reading is never a fresh sample and marks only its operation missed', async () => {
    const h = await harness();
    try {
      // Idle: a zero changes neither worker value.
      await h.sample();
      const idle = h.w.record.memorySampleOrdinal;
      h.world.files.set(h.current, '0\n');
      await h.sample();
      expect(h.w.record.memorySampleOrdinal).toBe(idle);
      expect(h.w.record.sampledMemoryBytes).toBe(12345);

      h.world.files.set(h.current, '12345\n');
      const a = await h.begin(11);
      await h.sample();
      h.world.files.set(h.current, '0\n');
      const ordinal = h.w.record.memorySampleOrdinal;
      await h.sample();
      expect(h.w.record.memorySampleOrdinal).toBe(ordinal);
      expect(h.w.record.sampledMemoryBytes).toBe(12345);
      h.world.files.set(h.current, '16384\n');
      await h.sample();
      await h.finish();
      const ra = await a.settled;
      expect(ra.memorySampleCount).toBeNull();
      expect(ra.memoryPeakSampledBytes).toBe(16384);
      expect(h.w.record.memorySampleOrdinal).toBe(ordinal + 1);

      const b = await h.begin(12);
      await h.sample();
      await h.finish();
      const rb = await b.settled;
      expect(rb.memorySampleCount).toBe(1);
      expect(rb.memoryPeakSampledBytes).toBe(16384);
    } finally {
      await h.close();
    }
  });

  test('a late reading never lowers the worker peak', async () => {
    const h = await harness();
    try {
      const peak = `${h.world.sliceDir(1)}/memory.peak`;
      h.world.files.set(peak, '16384\n');
      const held = h.hold('memory.current');
      await waitFor(() => h.pendingTimers() === 1);
      h.fire();
      await held.started;
      // The begin boundary reads the newer, higher peak while the old reading is held.
      h.world.files.set(peak, '32768\n');
      const op = await h.begin(11, undefined, true);
      expect(h.w.record.workerMemoryPeakBytes).toBe(32768);
      const n = h.reads();
      held.release();
      await h.arrived(n);
      expect(h.w.record.workerMemoryPeakBytes).toBe(32768);
      await h.finish();
      expect((await op.settled).memoryPeakAtBeginBytes).toBe(32768);
    } finally {
      await h.close();
    }
  });
});

describe('enforcement before diagnostics', () => {
  test('a held diagnostic reading never delays the elapsed budget of a tick', async () => {
    for (const target of ['none', 'pids.events', 'memory.current', 'memory.peak']) {
      const h = await harness();
      const op = await h.begin(11, 40);
      // A tick within the budget starts the diagnostic reading that stays held.
      const held = target === 'none' ? null : h.hold(target);
      try {
        await waitFor(() => h.pendingTimers() === 1);
        h.fire();
        if (held !== null) await held.started;
        await waitFor(() => h.pendingTimers() === 1);
        await sleep(45);
        h.fire();
        const r = await op.settled;
        expect(r.status).toBe('budget-exceeded');
        expect(r.kill).toBe('elapsed-budget');
        expect((await h.w.outcome).record.attribution).toBe('elapsed-budget');
      } finally {
        held?.release();
        expect(await h.ex.close()).toBe('clean');
      }
    }
  });

  test('a stuck memory reading never stops later ticks, which count it missed', async () => {
    const h = await harness();
    const held = h.hold('memory.current');
    try {
      const op = await h.begin(11);
      await waitFor(() => h.pendingTimers() === 1);
      h.fire();
      await held.started;
      // The sampler keeps its interval: each later tick runs, and only skips the memory reading.
      for (let i = 0; i < 3; i++) {
        await waitFor(() => h.pendingTimers() === 1);
        h.fire();
      }
      await waitFor(() => h.pendingTimers() === 1);
      await h.finish();
      const r = await op.settled;
      expect(r.status).toBe('completed');
      expect(r.memorySampleCount).toBeNull();
    } finally {
      held.release();
      await h.close();
    }
  });

  test('a stuck CPU reading is missed, and the tick still applies the elapsed budget', async () => {
    const h = await harness();
    const op = await h.begin(11, 40);
    const held = h.hold('cpu.stat');
    try {
      await waitFor(() => h.pendingTimers() === 1);
      await sleep(45);
      h.fire();
      await held.started;
      const r = await op.settled;
      expect(r.kill).toBe('elapsed-budget');
    } finally {
      held.release();
      expect(await h.ex.close()).toBe('clean');
    }
  });

  test('a stuck CPU reading is never started twice; three misses end the worker', async () => {
    const h = await harness();
    const held = h.hold('cpu.stat');
    try {
      await waitFor(() => h.pendingTimers() === 1);
      h.fire();
      await held.started;
      for (let i = 0; i < 2; i++) {
        await waitFor(() => h.pendingTimers() === 1);
        h.fire();
      }
      expect((await h.w.outcome).record.attribution).toBe('observation-lost');
    } finally {
      held.release();
      expect(await h.ex.close()).toBe('clean');
    }
  });
});

describe('readings that are newer than a record', () => {
  test('a start mark tells a reading that started after it; records change nothing', async () => {
    const h = await harness();
    try {
      await h.sample();
      const held = h.hold('memory.current');
      await waitFor(() => h.pendingTimers() === 1);
      h.fire();
      await held.started;
      // The mark is taken once, for example when a load ends, while a reading is in flight.
      h.world.files.set(h.current, '838860800\n');
      const mark = h.w.record.memoryReadsStarted ?? Number.NaN;
      const ordinal = h.w.record.memorySampleOrdinal;
      // More records while the reading is in flight change nothing.
      for (let i = 0; i < 5; i++) expect(h.w.record.memoryReadsStarted).toBe(mark);
      const n = h.reads();
      held.release();
      await h.arrived(n);
      // The reading arrived and counts, but it started before the mark: not newer than it.
      expect(h.w.record.memorySampleOrdinal).toBe(ordinal + 1);
      expect(h.w.record.sampledMemoryBytes).toBe(12345);
      expect(h.w.record.sampledMemoryReadOrdinal).toBe(mark);

      // The first reading that starts after the mark is the fresh one.
      await h.sample();
      expect(h.w.record.sampledMemoryReadOrdinal).toBe(mark + 1);
      expect(h.w.record.sampledMemoryBytes).toBe(838860800);
    } finally {
      await h.close();
    }
  });

  test('records taken while each reading is in flight never hide a reading', async () => {
    const h = await harness();
    try {
      const start = h.w.record.memorySampleOrdinal;
      for (let i = 0; i < 3; i++) {
        const held = h.hold('memory.current');
        await waitFor(() => h.pendingTimers() === 1);
        h.fire();
        await held.started;
        void h.w.record;
        const n = h.reads();
        held.release();
        await h.arrived(n);
        void h.w.record;
      }
      expect(h.w.record.memorySampleOrdinal).toBe(start + 3);
      expect(h.w.record.memoryReadsStarted).toBe(3);
      expect(h.w.record.sampledMemoryReadOrdinal).toBe(3);
    } finally {
      await h.close();
    }
  });
});

describe('boundary diagnostics stay off ordinary operations', () => {
  test('held memory.stat and memory.peak reads never delay an ordinary settlement', async () => {
    for (const target of ['memory.stat', 'memory.peak']) {
      const h = await harness();
      const op = await h.begin(11);
      const held = h.hold(target);
      try {
        await h.finish();
        const r = await settledSoon(op);
        if (r === 'open') throw new Error(`settlement waited for ${target}`);
        expect(r.status).toBe('completed');
        expect('memoryPeakAtEndBytes' in r).toBe(false);
      } finally {
        held.release();
        await h.close();
      }
    }
  });

  test('an evidence operation waits for its end diagnostics and records them', async () => {
    const h = await harness();
    try {
      const op = await h.begin(11, undefined, true);
      const held = h.hold('memory.stat');
      await h.finish();
      await held.started;
      expect(await settledSoon(op)).toBe('open');
      held.release();
      const r = await op.settled;
      expect(r.memoryPeakAtEndBytes).toBe(4096);
      expect(r.pageFaults).toBe(0);
    } finally {
      await h.close();
    }
  });
});
