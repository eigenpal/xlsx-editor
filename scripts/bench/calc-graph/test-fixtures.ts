// Synthetic study records of the formula benchmark tests (workbook-formulas task 7.1).
// Test-only. Every value is a constant of this file: the counts are the closed forms of the
// table at the caps (`expectedCounts`), which generate nothing, and the CPU readings grow by
// fixed steps. Nothing here runs a workload, a process or a worker.
import type { CaseId } from './cases';
import {
  type CpuStat,
  EVIDENCE_SCHEMA,
  type OpSample,
  type PassRecord,
  evaluateBenchEvidence,
  expectedCounts,
  expectedLimits,
} from './evidence';
import { BENCH_PROFILE, PROFILE_ID, profileSha256 } from './profile';
import { BENCH_WORKLOADS } from './workload-table';

export const PINS = Object.freeze({
  commit: 'c'.repeat(40),
  seccompSha256: '1'.repeat(64),
  gateBundleSha256: '2'.repeat(64),
  payloadBundleSha256: '3'.repeat(64),
  imageId: `sha256:${'4'.repeat(64)}`,
  node: 'v24.1.0',
});

/** The CPU of one span: usage, periods and throttled periods. */
export type Span = readonly [usage: number, periods: number, throttled: number];

/** The spans of a good pass: 200 ms of CPU, within the quota bound, throttled when slowed. */
export const SPANS: Readonly<Record<CaseId, Span>> = {
  normal: [200_000, 2, 0],
  'slowdown-4x': [200_000, 8, 7],
};
/** The wall time of one timed operation and of one window of a good pass. */
export const WALLS: Readonly<Record<CaseId, number>> = {
  normal: 200_000,
  'slowdown-4x': 800_000,
};

export interface PassEdits {
  /** The CPU of the timed operation (`op`) or the window (`win`) of a workload. */
  readonly span?: (index: number, part: 'op' | 'win') => Span | undefined;
  /** A last change of each sample. */
  readonly sample?: (s: OpSample, index: number) => OpSample;
  readonly pass?: Partial<PassRecord>;
}

/** A pass at the caps that every check accepts, with `edits` applied. */
export function goodPass(id: CaseId, edits: PassEdits = {}): PassRecord {
  let c: CpuStat = { usageMicros: 0, periods: 0, throttled: 0, throttledMicros: 0 };
  const span = ([usage, periods, throttled]: Span) => {
    const before = c;
    c = {
      usageMicros: c.usageMicros + usage,
      periods: c.periods + periods,
      throttled: c.throttled + throttled,
      throttledMicros: c.throttledMicros + throttled * 75_000,
    };
    return { before, after: c };
  };
  const samples = BENCH_WORKLOADS.map((w, i): OpSample => {
    const counts = expectedCounts(w, 'caps');
    const op = span(edits.span?.(i, 'op') ?? SPANS[id]);
    const win = span(
      edits.span?.(i, 'win') ?? (id === 'normal' ? [400_000, 4, 0] : [400_000, 16, 15])
    );
    const s: OpSample = {
      workload: w.id,
      cap: w.cap,
      expected: counts,
      reported: {
        ...counts,
        digest: BENCH_PROFILE.results[w.id as keyof typeof BENCH_PROFILE.results],
      },
      wallMicros: WALLS[id],
      workerMicros: WALLS[id] - 10_000,
      ...op,
      verified: true,
      window: { repeats: 2, wallMicros: 2 * WALLS[id], ...win, confirmed: true },
    };
    return edits.sample ? edits.sample(s, i) : s;
  });
  const recorded = samples.reduce(
    (sum, s) => sum + 2 + 2 + 6 + 2 * (s.window?.repeats ?? 0) + 2,
    0
  );
  return {
    case: id,
    size: 'caps',
    preflight: { controllers: ['cpu', 'memory', 'pids'], reaped: 'clean' },
    limits: expectedLimits(id),
    samples,
    stopped: null,
    memoryPeakBytes: 1 << 20,
    memoryEvents: { before: { oom: 0, oomKill: 0, max: 0 }, after: { oom: 0, oomKill: 0, max: 0 } },
    groupStable: true,
    // Each workload: prepare, measure and confirm send two records, verify six, and each repeat
    // of the window two.
    meter: {
      accepted: recorded,
      dropped: 0,
      callbackErrors: 0,
      recorded,
    },
    supervisorClose: {
      residents: 1,
      jobsCancelled: 0,
      unverifiedCleanups: 0,
      sessionsRetained: 0,
      retainedStorageBytes: 0,
      heldSlots: 0,
    },
    reap: 'clean',
    workerGroupsLeft: 0,
    storeRemoved: true,
    ...edits.pass,
  };
}

/**
 * A study evidence file as the study writes it, with its verdicts computed from its passes.
 * `checkBenchEvidence` accepts it with `PINS` when the passes are good.
 */
export function goodEvidence(normal = goodPass('normal'), slow = goodPass('slowdown-4x')) {
  const evidence = {
    schema: EVIDENCE_SCHEMA,
    profile: { id: PROFILE_ID, sha256: profileSha256() },
    pins: { ...PINS },
    passes: [normal, slow],
  };
  return { ...evidence, verdicts: evaluateBenchEvidence(evidence, PINS) };
}

const CLEAN_REAP = {
  cgroupGone: true,
  unitsLeft: false,
  containersLeft: false,
  imageLeft: false,
  transientLeft: 0,
  clean: true,
  removedContainers: 0,
};

/** A launcher report that `reportGaps` accepts for `goodEvidence`. */
export function goodReport(): Record<string, unknown> {
  return {
    namespace: 'fresh',
    kind: 'formula',
    profile: { id: PROFILE_ID, sha256: profileSha256() },
    guards: {
      load: true,
      cpuPressure: true,
      memory: true,
      node24: true,
      delegated: true,
      socket: true,
      idle: true,
    },
    envelope: { parent: 'verified', work: 'verified' },
    pins: { ...PINS },
    supervisorExit: 0,
    results: 'read',
    cases: [
      { case: 'normal', pass: true },
      { case: 'slowdown-4x', pass: true },
    ],
    check: { ok: true, reason: null, passed: 2, total: 2, expected: 2 },
    passed: 2,
    total: 2,
    evidence: 'read',
    storeRemoved: true,
    unexpectedOutputs: 0,
    reap: { ...CLEAN_REAP, siblings: { u: { ...CLEAN_REAP } } },
  };
}
