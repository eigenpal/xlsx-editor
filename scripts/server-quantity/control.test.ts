// An in-process control of the manual quantity study (server-workbook-calculation tasks 3.7 and
// 8.3). The real supervisor, admission, residency, journal, runner, transport and the production
// writer handlers, its calculation included, run in the normal capsule of the fake executor over a
// memory store. No worker process and no live run. The only input is the committed fixture. The
// planned loss goes through the production loss gate of the workbook study, over the fake executor.
import { describe, expect, test } from 'bun:test';
import {
  type RegionLayout,
  type RegionStore,
  checkRange,
  layoutFor,
} from '../../packages/server/src/residency/region-store';
import type { SupervisorLimitsInput } from '../../packages/server/src/supervisor/limits';
import { WorkbookSupervisor } from '../../packages/server/src/supervisor/supervisor';
import { createManualClock } from '../../packages/server/src/transport/clock';
import { writerHandlers } from '../../packages/server/src/workbook-writer/handlers';
import { FakeExecutor } from '../../packages/server/src/supervisor/__tests__/fakes';
import { WRITER_LIMITS } from '../../packages/server/src/supervisor/__tests__/writer-host';
import { linuxExecutorPort } from '../../packages/server/src/supervisor/linux-port';
import { type ResidentExecutor, createLossGate } from '../server-calculation/worker-loss';
import { EXPECTED_METRICS, EXPECTED_SEQUENCES, QUANTITY_MAX_OUTPUT_BYTES } from './fixture';
import { QUANTITY_PLANS, type QuantityVariant, copyQuantityRun, metricMismatches } from './metrics';
import { type QuantityParts, runQuantityFixture } from './run';

const KiB = 1024;

/**
 * The writer host limits with room for one saved copy of the study bound: a 64 KiB save slot,
 * and a job channel that carries it with its header.
 */
const LIMITS: SupervisorLimitsInput = (() => {
  const t = WRITER_LIMITS.transport ?? {};
  return {
    ...WRITER_LIMITS,
    residency: {
      ...WRITER_LIMITS.residency,
      saveSlotBytes: QUANTITY_MAX_OUTPUT_BYTES,
      totalStorageBytes: 128 * KiB,
    },
    transport: {
      ...t,
      channels: {
        ...(t.channels as object),
        job: { pageBytes: KiB, windowPages: 2, maxBodyBytes: 128 * KiB },
      },
    } as SupervisorLimitsInput['transport'],
  };
})();

/** A memory region store of at most 128 KiB: the test double of the writer host, with a copy slot. */
class ControlStore implements RegionStore {
  readonly bytes: Uint8Array;
  constructor(readonly layout: RegionLayout) {
    if (layout.totalBytes > 128 * KiB) throw new RangeError('control store too large');
    this.bytes = new Uint8Array(layout.totalBytes);
  }
  async write(region: number, offset: number, data: Uint8Array): Promise<void> {
    const r = checkRange(this.layout, region, offset, data.byteLength);
    this.bytes.set(data, r.start + offset);
  }
  async read(region: number, offset: number, into: Uint8Array): Promise<void> {
    const r = checkRange(this.layout, region, offset, into.byteLength);
    into.set(this.bytes.subarray(r.start + offset, r.start + offset + into.byteLength));
  }
  async zero(region: number, length: number): Promise<void> {
    const r = checkRange(this.layout, region, 0, length);
    this.bytes.fill(0, r.start, r.start + length);
  }
  async sync(): Promise<void> {}
}

/**
 * Parts over the fake executor, and a pump that moves its clock while the study runs. The loss gate
 * allows its one loss only in the `recover` case, as `liveWriterParts` maps the case IDs.
 */
function controlParts(variant: QuantityVariant) {
  const clock = createManualClock(1_000);
  const exec = new FakeExecutor(
    clock,
    () => {
      const w = writerHandlers({
        maxInputBytes: 64 * KiB,
        maxPageBytes: 4 * KiB,
        maxChunkBytes: KiB,
      });
      return {
        open: w.open,
        view: w.view,
        write: w.write,
        confirm: w.confirm,
        save: w.save,
        calculate: w.calculate,
      };
    },
    LIMITS
  );
  const store = new ControlStore(layoutFor(exec.limits.residency));
  // The gate forwards to the fake executor, which is always ready. Its workers have the members
  // that the gate reads (`state`, `close`), so the cast changes no behavior.
  const forward = {
    ready: true,
    startResident: (spec: { readonly mode: number }) => exec.startResident(spec),
    forgetJob: (job: number) => exec.forgetJob(job),
    reap: () => exec.reap(),
  } as unknown as ResidentExecutor;
  const gate = createLossGate(forward, variant === 'recover' ? 'recover' : 'stored-values');
  const parts: QuantityParts = {
    compose: (hooks) =>
      WorkbookSupervisor.create({
        executor: linuxExecutorPort(gate.executor),
        store,
        clock,
        limits: LIMITS,
        sessionFormat: 'editable',
        ...hooks,
      }),
    now: () => Math.floor(clock.now() * 1000),
    launches: () => exec.workers.length,
    loseWorker: () => gate.loseWorker(),
  };
  async function pumped<T>(work: Promise<T>): Promise<T> {
    let done = false;
    void work.then(
      () => (done = true),
      () => (done = true)
    );
    for (let i = 0; i < 4000 && !done; i++) {
      clock.advance(50);
      await exec.flush();
    }
    return work;
  }
  return { parts, pumped, exec };
}

async function controlRun(variant: QuantityVariant) {
  const { parts, pumped, exec } = controlParts(variant);
  const run = await pumped(runQuantityFixture(parts, { recover: variant === 'recover' }));
  return { run, exec };
}

describe('quantity.manual in process', () => {
  for (const variant of ['normal', 'recover'] as const)
    test(`${variant}: the production writer gives every step and count of the plan`, async () => {
      const { run, exec } = await controlRun(variant);
      expect(run.variant).toBe(variant);
      expect(run.steps.filter((s) => s.outcome !== 'ok')).toEqual([]);
      expect(run.steps.map((s) => s.step)).toEqual([...QUANTITY_PLANS[variant]]);
      expect(metricMismatches(variant, run.metrics)).toEqual([]);
      expect(run.metrics).toMatchObject(EXPECTED_METRICS[variant]);
      expect(run.metrics.resultSequences).toEqual([...EXPECTED_SEQUENCES[variant]]);
      expect(run.metrics.savedCurrent).toBe(1);
      expect(run.pass).toBe(true);
      // One worker for each launch that the study counted; the study closed its supervisor.
      expect(exec.workers.length).toBe(EXPECTED_METRICS[variant].launches);
      expect(exec.workers.every((w) => w.state === 'ended')).toBe(true);
      // The result is plain contract data: a copy keeps it exactly.
      expect(copyQuantityRun(JSON.parse(JSON.stringify(run)))).toEqual(run);
    });

  test('the loss gate refuses a loss in the normal case: the recover variant stops there', async () => {
    const { parts, pumped } = controlParts('normal');
    const run = await pumped(runQuantityFixture(parts, { recover: true }));
    expect(run.steps.at(-1)).toEqual({ step: 'worker-lost', outcome: 'refused' });
    expect(run.metrics.launches).toBe(1);
    expect(run.pass).toBe(false);
  });

  test('an input that is not the fixture stops before the composition', async () => {
    const { parts, exec } = controlParts('normal');
    const run = await runQuantityFixture(parts, { path: 'fixtures/items/missing.xlsx' });
    expect(run.steps).toEqual([{ step: 'input', outcome: 'refused' }]);
    expect(exec.workers.length).toBe(0);
    expect(run.pass).toBe(false);
  });
});
