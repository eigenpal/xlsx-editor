// Synthetic records and in-process parts of the writer study tests (server-workbook-calculation
// task 2.3). Test-only. A synthetic record models one passing production case of `exercise.ts`;
// its readings and opens are those of the workbook study fixtures for the boundary case. The
// in-process parts run the real exercise, supervisor, admission, residency, transport, capsule,
// writer handlers, journal and receipt window over the supervisor test executor double, which
// keeps every worker in this process. No process, worker, unit or container starts, and no
// signal is sent.
import {
  type RegionLayout,
  type RegionStore,
  checkRange,
  layoutFor,
} from '../../packages/server/src/residency/region-store';
import { DESIGN_RESIDENCY_PROFILE } from '../../packages/server/src/residency/limits';
import { FakeExecutor } from '../../packages/server/src/supervisor/__tests__/fakes';
import { CAPSULE_TRANSPORT_LIMITS } from '../../packages/server/src/supervisor/capsule-payload';
import { resolveSupervisorLimits } from '../../packages/server/src/supervisor/limits';
import { WorkbookSupervisor } from '../../packages/server/src/supervisor/supervisor';
import { createManualClock } from '../../packages/server/src/transport/clock';
import { writerHandlers } from '../../packages/server/src/workbook-writer/handlers';
import { PROFILE_ID, WORKBOOK_PROFILE, profileSha256 } from '../server-calculation/profile';
import type { CaseParts } from '../server-calculation/study-run';
import { PINS, goodActivations, goodSamples } from '../server-calculation/test-fixtures';
import { createLossGate } from '../server-calculation/worker-loss';
import {
  ACTIVATION_PLAN,
  CASE_IDS,
  CASE_STEPS,
  type WriterCaseId,
  CASE_PLAN,
  SAMPLE_PLAN,
  expectedCounts,
  expectedLaunches,
} from './cases';
import {
  BOUNDARY_CASE,
  EVIDENCE_SCHEMA,
  type WriterCaseRecord,
  evaluateWriterEvidence,
  reopenIndices,
} from './evidence';
import { expectedTelemetry } from './events';

export { PINS };

/** The event summary of a passing case. A planned loss retires as `connection-closed`. */
export function goodTelemetry(id: WriterCaseId): Record<string, number> {
  const t: Record<string, number> = { ...expectedTelemetry(id) };
  t['retired.connection-closed'] = CASE_PLAN[id].losses;
  return t;
}

/** The synthetic length of every copy of a synthetic save case. No run fixes it. */
export const SYNTHETIC_COPY_BYTES = 3500;

/** The byte counts of a passing synthetic case. */
export function goodBytes(id: WriterCaseId) {
  const p = CASE_PLAN[id];
  return {
    copyBytes: p.saves * SYNTHETIC_COPY_BYTES,
    reopenBytes: p.reopens > 0 ? SYNTHETIC_COPY_BYTES : 0,
  };
}

/** A case record that every check accepts, with `edit` applied. */
export function goodRecord(
  id: WriterCaseId,
  edit: Partial<WriterCaseRecord> = {}
): WriterCaseRecord {
  const plan = ACTIVATION_PLAN[id];
  return {
    case: id,
    preflight: { controllers: ['cpu', 'memory', 'pids'], reaped: 'clean' },
    // The readings of the workbook case, with the names of the writer plan.
    samples: goodSamples(BOUNDARY_CASE[id]).map((s, i) => ({ ...s, step: SAMPLE_PLAN[id][i]![0] })),
    exercise: {
      case: id,
      steps: CASE_STEPS[id].map((step) => ({ step, outcome: 'ok' })),
      counts: { ...expectedCounts(id, goodBytes(id)) },
      pass: true,
    },
    fault: null,
    eventsDropped: 0,
    telemetry: goodTelemetry(id),
    // The opens of the workbook case, with the modes of the writer plan; a reopen read the copy.
    activations: goodActivations(BOUNDARY_CASE[id]).map((a, i) => ({
      ...a,
      mode: plan[i]!.mode,
      views: plan[i]!.views,
      ...(reopenIndices(id).includes(i)
        ? {
            work: {
              ...a.work,
              compressedBytes: SYNTHETIC_COPY_BYTES,
              temporaryBytes: a.work.temporaryBytes - a.work.compressedBytes + SYNTHETIC_COPY_BYTES,
            },
          }
        : {}),
    })),
    activationFaults: 0,
    supervisorClose: {
      residents: 0,
      jobsCancelled: 0,
      unverifiedCleanups: 0,
      sessionsRetained: 0,
      retainedStorageBytes: 0,
      heldSlots: 0,
    },
    launches: expectedLaunches(id),
    reap: 'clean',
    workerGroupsLeft: 0,
    storeRemoved: true,
    ...edit,
  };
}

/** An evidence file as the study writes it, with its verdicts computed from its records. */
export function goodEvidence(
  records: readonly WriterCaseRecord[] = CASE_IDS.map((id) => goodRecord(id))
) {
  const evidence = {
    schema: EVIDENCE_SCHEMA,
    profile: { id: PROFILE_ID, sha256: profileSha256() },
    pins: { ...PINS },
    cases: records,
  };
  return { ...evidence, verdicts: evaluateWriterEvidence(evidence, PINS) };
}

/** The profile store in memory. Its size comes from the trusted profile only. */
export class ProfileStore implements RegionStore {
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
 * of each worker group (41 MiB in `usage` below).
 */
const READINGS = {
  memoryPeakAtBeginBytes: 30 << 20,
  memoryPeakAtEndBytes: 40 << 20,
  pageFaults: 900,
  majorPageFaults: 0,
};
type Started = ReturnType<FakeExecutor['startResident']>;

function withReadings(started: Started): Started {
  if (!started.ok) return started;
  const worker = started.value;
  const begin: (typeof worker)['begin'] = async (request) => {
    const scope = await worker.begin(request);
    if (!scope.ok) return scope;
    const settled = scope.value.settled.then((record) => ({
      ...record,
      memorySampleCount: 1,
      memoryPeakSampledBytes: record.memoryPeakSampledBytes ?? 36 << 20,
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

export interface InProcessOptions {
  /** `false`: the planned loss closes nothing. */
  readonly loss?: boolean;
  /** The executor of the double, for a test that changes it. */
  readonly onExecutor?: (exec: FakeExecutor) => void;
}

/** Parts of one case over the in-process executor, with the production composition inputs. */
export function inProcessParts(id: WriterCaseId, options: InProcessOptions = {}): CaseParts {
  const clock = createManualClock(1_000);
  // The handlers of `payload-writer.ts`, one closure per worker as in a process.
  const exec = new FakeExecutor(clock, () =>
    writerHandlers({
      maxInputBytes: CAPSULE_TRANSPORT_LIMITS.channels.job.maxBodyBytes,
      maxPageBytes: CAPSULE_TRANSPORT_LIMITS.channels.edit.pageBytes,
      maxChunkBytes: DESIGN_RESIDENCY_PROFILE.ioChunkBytes,
    })
  );
  const limits = resolveSupervisorLimits(LIMITS);
  if (!limits.ok) throw new Error(limits.reason);
  // The double's workers take the capsule transport limits of production, not its tiny ones.
  Object.defineProperty(exec, 'limits', { value: limits.value });
  options.onExecutor?.(exec);
  const gate = createLossGate(
    Object.freeze({
      ready: true,
      startResident: (spec: { readonly mode: number }) => withReadings(exec.startResident(spec)),
      forgetJob: (job: number) => exec.forgetJob(job),
      reap: () => exec.reap(),
    }) as never,
    id === 'recover' ? 'recover' : 'stored-values'
  );
  let running = true;
  // Deliver link bytes and move the supervisor clock while the case runs: one millisecond per
  // turn, so no deadline is skipped.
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
        sessionFormat: 'editable',
        measureWorkbookOpen: true,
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
    // The supervisor clock in microseconds, as the process clock gives both in a live run.
    now: () => (last = Math.max(clock.now() * 1000, last + 1)),
  };
}
