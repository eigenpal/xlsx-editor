// The production exercise of the workbook study, run in process (server-workbook-calculation task
// 2.2). Test-only. The real exercise, supervisor, admission, residency, transport, capsule,
// workbook handlers and snapshot reader run over the supervisor test executor double, which keeps
// every worker in this process. The input is the committed 3 KiB fixture. No process, worker,
// unit or container starts, and no signal is sent. The outside readings are synthetic and
// consistent, so the records test the event summary, the counts and the steps of each case.
import { describe, expect, test } from 'bun:test';
import { statSync } from 'node:fs';
import { join } from 'node:path';
import {
  type RegionLayout,
  type RegionStore,
  checkRange,
  layoutFor,
} from '../../packages/server/src/residency/region-store';
import { SAMPLE_INTERVAL_MS } from '../../packages/server/src/isolation/watchdog';
import { FakeExecutor } from '../../packages/server/src/supervisor/__tests__/fakes';
import { CAPSULE_TRANSPORT_LIMITS } from '../../packages/server/src/supervisor/capsule-payload';
import { resolveSupervisorLimits } from '../../packages/server/src/supervisor/limits';
import { WorkbookSupervisor } from '../../packages/server/src/supervisor/supervisor';
import { createManualClock } from '../../packages/server/src/transport/clock';
import { DEFAULT_WORKBOOK_ACCESS_LIMITS } from '../../packages/server/src/workbook-access/limits';
import { workbookHandlers } from '../../packages/server/src/workbook/handlers';
import { snapshotReader } from '../../packages/server/src/workbook/snapshot-reader';
import {
  ACTIVATION_PLAN,
  CASE_IDS,
  FIXTURE_OPEN_WORK,
  UPLOAD_BYTES,
  type WorkbookCaseId,
  expectedCounts,
} from './cases';
import { type Gap, checkCase, checkWorkbookEvidence } from './evidence';
import { exercise } from './exercise';
import type { Exercise } from './exercise-types';
import { PROFILE_ID, WORKBOOK_PROFILE, profileSha256 } from './profile';
import { type CaseParts, runCase, studyRecords } from './study-run';
import { LOSS_CAUSES, expectedTelemetry } from './telemetry';
import { PINS } from './test-fixtures';
import { createLossGate } from './worker-loss';

const root = join(import.meta.dir, '../..');
const codes = (gaps: readonly Gap[]) => gaps.map((g) => g.code);

/** The profile store in memory. Its size comes from the trusted profile only. */
class ProfileStore implements RegionStore {
  readonly bytes: Uint8Array;
  constructor(readonly layout: RegionLayout) {
    if (layout.totalBytes > 16 << 20) throw new RangeError('profile store too large');
    this.bytes = new Uint8Array(layout.totalBytes);
  }
  async write(region: number, offset: number, data: Uint8Array) {
    const r = checkRange(this.layout, region, offset, data.byteLength);
    this.bytes.set(data, r.start + offset);
  }
  async read(region: number, offset: number, into: Uint8Array) {
    const r = checkRange(this.layout, region, offset, into.byteLength);
    into.set(this.bytes.subarray(r.start + offset, r.start + offset + into.byteLength));
  }
  async zero(region: number, length: number) {
    const r = checkRange(this.layout, region, 0, length);
    this.bytes.fill(0, r.start, r.start + length);
  }
  async sync() {}
}

const LIMITS = { ...WORKBOOK_PROFILE.supervisor, transport: CAPSULE_TRANSPORT_LIMITS };

/**
 * The boundary readings that a live resident worker gives each operation record, for the
 * executor double, which gives none. Synthetic and consistent: below the first outside reading
 * of each worker group (41 MiB in `usage` below). Every other member reaches the double.
 */
const READINGS = {
  memoryPeakAtBeginBytes: 30 << 20,
  memoryPeakAtEndBytes: 40 << 20,
  pageFaults: 900,
  majorPageFaults: 0,
};
type Started = ReturnType<FakeExecutor['startResident']>;
/**
 * How a live worker can time an operation that the double times in whole milliseconds: `extraMs`
 * adds a fraction or more of a millisecond to each elapsed time, as the process clock does, and
 * `tick: false` gives an operation that no watchdog sample fell in (no sampled peak).
 */
interface Timing {
  readonly extraMs?: number;
  readonly tick?: boolean;
}
function withReadings(started: Started, timing: Timing = {}): Started {
  if (!started.ok) return started;
  const worker = started.value;
  const begin: (typeof worker)['begin'] = async (request) => {
    const scope = await worker.begin(request);
    if (!scope.ok) return scope;
    const settled = scope.value.settled.then((record) => ({
      ...record,
      elapsedMs: record.elapsedMs + (timing.extraMs ?? 0),
      memorySampleCount: timing.tick === false ? 0 : 1,
      memoryPeakSampledBytes:
        timing.tick === false ? null : (record.memoryPeakSampledBytes ?? 36 << 20),
      ...READINGS,
    }));
    return { ok: true, value: { ...scope.value, settled } };
  };
  const proxy = new Proxy(worker, {
    get(target, key) {
      if (key === 'begin') return begin;
      const value = Reflect.get(target, key, target);
      return typeof value === 'function' ? value.bind(target) : value;
    },
  });
  return { ok: true, value: proxy };
}

/** Parts of one case over the in-process executor, with the production composition inputs. */
function inProcessParts(
  id: WorkbookCaseId,
  options: { readonly loss?: boolean; readonly readings?: boolean; readonly timing?: Timing } = {}
): CaseParts {
  const clock = createManualClock(1_000);
  const exec = new FakeExecutor(clock, () => {
    // The handlers of `payload-workbook.ts`, one closure per worker as in a process.
    const h = workbookHandlers(snapshotReader, {
      maxInputBytes: DEFAULT_WORKBOOK_ACCESS_LIMITS.maxUploadBytes,
      maxPageBytes: CAPSULE_TRANSPORT_LIMITS.channels.edit.pageBytes,
    });
    return { open: h.open, view: h.view };
  });
  const limits = resolveSupervisorLimits(LIMITS);
  if (!limits.ok) throw new Error(limits.reason);
  // The double's workers take the capsule transport limits of production, not its tiny ones.
  Object.defineProperty(exec, 'limits', { value: limits.value });
  const gate = createLossGate(
    Object.freeze({
      ready: true,
      startResident: (spec: { readonly mode: number }) =>
        options.readings === false
          ? exec.startResident(spec)
          : withReadings(exec.startResident(spec), options.timing),
      forgetJob: (job: number) => exec.forgetJob(job),
      reap: () => exec.reap(),
    }) as never,
    id
  );
  let running = true;
  // Deliver link bytes and move the supervisor clock while the case runs, as the process links
  // and the process clock would: one millisecond per turn, so no deadline is skipped.
  const pump = (async () => {
    while (running) {
      for (const w of exec.workers) w.pair.deliver();
      clock.advance(1);
      await new Promise<void>((r) => setImmediate(r));
    }
  })();
  const live = () => exec.workers.filter((w) => w.state !== 'ended');
  let last = 0;
  const reads = new Map<string, number>();
  return {
    open: async () => ({ controllers: ['cpu', 'memory', 'pids'], reaped: 'clean' }),
    prepare: async () => ({
      workerGroups: async () => live().map((w) => `w${exec.workers.indexOf(w)}`),
      matchesLaunch: (group, n) => group === `w${n - 1}`,
      limits: async () => ({ ...WORKBOOK_PROFILE.worker }),
      // Synthetic readings: each worker group grows its own peak and CPU at each reading.
      async usage(group) {
        const n = (reads.get(group) ?? 0) + 1;
        reads.set(group, n);
        return {
          memoryPeakBytes: (40 + n) << 20,
          memoryCurrentBytes: 32 << 20,
          oom: 0,
          oomKill: 0,
          memoryMaxEvents: 0,
          // One millisecond of CPU per reading: below any wall time times `pidsMax`.
          cpuUsageMicros: 1_000 * n,
          cpuThrottled: 0,
          pidsPeak: 6,
          pidsMaxEvents: 0,
        };
      },
      pidsCurrent: async () => 5,
      workOomKills: async () => 0,
    }),
    compose: (hooks) =>
      WorkbookSupervisor.create({
        executor: gate.executor as never,
        store: new ProfileStore(layoutFor(limits.value.residency)),
        clock,
        limits: LIMITS,
        sessionFormat: 'workbook',
        ...hooks,
      }),
    launches: () => exec.workers.length,
    async closeExecutor() {
      running = false;
      await pump;
      return 'clean';
    },
    workerGroupsLeft: async () => live().length,
    disposeStore: async () => true,
    loseWorker: () => (options.loss === false ? Promise.resolve() : gate.loseWorker()),
    // The supervisor clock in microseconds: the outside readings and the operation records then
    // share one clock, as the process clock gives both in a live run. The manual clock moves in
    // whole milliseconds, so each call adds at least 1 µs, as a microsecond clock would.
    now: () => (last = Math.max(clock.now() * 1000, last + 1)),
  };
}

const BOUNDS = { ...WORKBOOK_PROFILE, caseDeadlineMs: 20_000 };
const header = { profile: { id: PROFILE_ID, sha256: profileSha256() }, pins: { ...PINS } };

describe('the production exercise in process', () => {
  test('passes every case with the exact counts and event summary of its workload', async () => {
    expect(statSync(join(root, 'fixtures/items/items-manual.xlsx')).size).toBe(UPLOAD_BYTES);
    const records = [];
    for (const id of CASE_IDS) {
      const r = await runCase(id, inProcessParts(id), exercise, BOUNDS);
      expect({ id, fault: r.fault, gaps: checkCase(r) }).toEqual({ id, fault: null, gaps: [] });
      expect(r.exercise!.counts).toEqual({ ...expectedCounts(id) });
      // One cold open, and one recovery after the loss; warm views on the same worker.
      expect(r.activations.map((a) => [a.mode, a.views])).toEqual(
        ACTIVATION_PLAN[id].map((a) => [a.mode, a.views])
      );
      // The double retires a lost worker as `connection-closed`; production may say `lost`.
      const summary: Record<string, number> = { ...r.telemetry };
      summary[LOSS_CAUSES[1]] = 0;
      expect(summary).toEqual({ ...expectedTelemetry(id) });
      records.push(r);
    }
    const out = studyRecords(header, CASE_IDS, records);
    expect(out.rows.every((row) => row.pass)).toBe(true);
    expect(out.accepted).toBe(true);
    // The written file reads back to the same verdict.
    expect(checkWorkbookEvidence(JSON.parse(JSON.stringify(out.evidence)), PINS)).toEqual({
      accepted: true,
      gaps: [],
    });
  }, 60_000);

  test('refuses observations taken before the replacement worker starts', async () => {
    const early: Exercise = async (rig) => {
      const first = new Map<string, Awaited<ReturnType<typeof rig.sample>>>();
      return exercise({
        ...rig,
        get events() {
          return rig.events;
        },
        get residencyEvents() {
          return rig.residencyEvents;
        },
        async sample(step) {
          if (step === 'load') {
            const loaded = await rig.sample(step);
            for (const name of ['recover', 'before-close']) first.set(name, await rig.sample(name));
            return loaded;
          }
          return first.get(step)!;
        },
      });
    };
    const r = await runCase('recover', inProcessParts('recover'), early, BOUNDS);
    expect(r.launches).toBe(2);
    expect(r.exercise?.pass).toBe(true);
    expect(r.samples.map((s) => s.groupNumber)).toEqual([1, 1, 1]);
    expect(r.activationFaults).toBeGreaterThan(0);
    expect(codes(checkCase(r))).toContain('activation-unpaired');
  });

  test('refuses a stale group even after a successful recovery', async () => {
    const parts = inProcessParts('recover');
    const r = await runCase(
      'recover',
      {
        ...parts,
        async prepare() {
          const source = await parts.prepare();
          if (!source) return null;
          return { ...source, workerGroups: async () => ['w0'] };
        },
      },
      exercise,
      BOUNDS
    );
    expect(r.launches).toBe(2);
    expect(r.activationFaults).toBe(0);
    expect(r.samples.map((s) => s.groupNumber)).toEqual([1, 1, 1]);
    expect(codes(checkCase(r))).toContain('sample-inconsistent');
  });

  test('refuses a case whose open readings are missing', async () => {
    // A worker that gives no boundary readings: a failure to read a counter never passes.
    const r = await runCase(
      'stored-values',
      inProcessParts('stored-values', { readings: false }),
      exercise,
      BOUNDS
    );
    const got = r.exercise === null ? [] : checkCase(r).map((g) => `${g.code}:${g.field}`);
    for (const k of [
      'memoryPeakAtBeginBytes',
      'memoryPeakAtEndBytes',
      'pageFaults',
      'majorPageFaults',
    ])
      expect(got).toContain(`open-unread:0:${k}`);
    // The pairing and the work of the open still hold.
    expect(r.activations.map((a) => a.mode)).toEqual(['new']);
    expect(r.activationFaults).toBe(0);
    expect({ ...r.activations[0]!.work }).toEqual({ ...FIXTURE_OPEN_WORK });
  }, 60_000);

  test('accepts fractional elapsed times, and an absent sample only for a short open', async () => {
    // The process clock gives fractional milliseconds. Keep the fraction through acceptance.
    for (const id of ['stored-values', 'recover'] as const) {
      const r = await runCase(
        id,
        inProcessParts(id, { timing: { extraMs: 0.205687 } }),
        exercise,
        BOUNDS
      );
      expect({ id, gaps: checkCase(r) }).toEqual({ id, gaps: [] });
      for (const a of r.activations) expect(a.open.elapsedMs! % 1).toBeCloseTo(0.205687, 8);
    }
    // A short open between two watchdog samples has no sampled peak, and still passes.
    const fast = await runCase(
      'recover',
      inProcessParts('recover', { timing: { extraMs: 0.205687, tick: false } }),
      exercise,
      BOUNDS
    );
    expect(checkCase(fast)).toEqual([]);
    expect(fast.activations.map((a) => a.open.peakMemoryBytes)).toEqual([null, null]);
    // An open of one interval or more always has a sample: an absent one is an unread reading.
    const slow = await runCase(
      'stored-values',
      inProcessParts('stored-values', { timing: { extraMs: SAMPLE_INTERVAL_MS, tick: false } }),
      exercise,
      BOUNDS
    );
    expect(checkCase(slow).map((g) => `${g.code}:${g.field}`)).toContain(
      'open-unread:0:peakMemoryBytes'
    );
    expect(slow.activationFaults).toBe(0);
  }, 60_000);

  test('refuses a recover case whose worker is not lost', async () => {
    const r = await runCase(
      'recover',
      inProcessParts('recover', { loss: false }),
      exercise,
      BOUNDS
    );
    const got = codes(checkCase(r));
    expect(got).toContain('outcome-failed');
    expect(got).toContain('exercise-failed');
    expect(got).toContain('launches-mismatch');
    expect(got).toContain('telemetry-mismatch');
    // No recovery open happened: one activation, not the planned two.
    expect(got).toContain('activation-modes');
  }, 60_000);

  test('refuses an exercise that reports a pass for the wrong case', async () => {
    // A misleading exercise: it runs the stored-values workload under the read-pages name.
    const misleading: Exercise = async (rig) => {
      const out = await exercise({ ...rig, caseId: 'stored-values' });
      return { ...out, case: rig.caseId };
    };
    const r = await runCase('read-pages', inProcessParts('read-pages'), misleading, BOUNDS);
    const got = codes(checkCase(r));
    expect(r.exercise!.pass).toBe(true);
    expect(got).toContain('steps-mismatch');
    expect(got).toContain('counts-mismatch');
    expect(got).toContain('telemetry-mismatch');
  }, 60_000);
});
