// Synthetic records of the workbook study tests (server-workbook-calculation task 2.2). Test-only.
// Each record models one passing production case of `exercise.ts`: its steps, its exact counts,
// its planned readings, its event summary and a clean close. Every value is a constant of this
// file or comes from the case plan. Nothing here starts a process, a worker, a unit or a
// container, or reads a workbook.
import type { Activation } from './activations';
import {
  ACTIVATION_PLAN,
  CASE_IDS,
  CASE_STEPS,
  FIXTURE_OPEN_WORK,
  SAMPLE_PLAN,
  type WorkbookCaseId,
  expectedCounts,
  expectedLaunches,
} from './cases';
import { EVIDENCE_SCHEMA, type WorkbookCaseRecord, evaluateWorkbookEvidence } from './evidence';
import type { OutsideSample } from './observations';
import { PROFILE_ID, WORKBOOK_PROFILE, profileSha256 } from './profile';
import { TELEMETRY_KEYS, type Telemetry, expectedTelemetry } from './telemetry';

export { expectedCounts } from './cases';

export const PINS = Object.freeze({
  commit: 'c'.repeat(40),
  seccompSha256: '1'.repeat(64),
  gateBundleSha256: '2'.repeat(64),
  payloadBundleSha256: '3'.repeat(64),
  imageId: `sha256:${'4'.repeat(64)}`,
  node: 'v24.1.0',
});

/** The design worker limits of one group, as the outside probe reads them. */
export const GOOD_LIMITS = Object.freeze({
  memoryMaxBytes: WORKBOOK_PROFILE.worker.memoryMaxBytes,
  swapMaxBytes: WORKBOOK_PROFILE.worker.swapMaxBytes,
  cpuQuotaMicros: WORKBOOK_PROFILE.worker.cpuQuotaMicros,
  cpuPeriodMicros: WORKBOOK_PROFILE.worker.cpuPeriodMicros,
  pidsMax: WORKBOOK_PROFILE.worker.pidsMax,
});

/** The step codes of the outside readings of each case. */
export const SAMPLE_STEPS: Readonly<Record<WorkbookCaseId, readonly string[]>> = Object.freeze(
  Object.fromEntries(CASE_IDS.map((id) => [id, Object.freeze(SAMPLE_PLAN[id].map(([s]) => s))]))
) as Readonly<Record<WorkbookCaseId, readonly string[]>>;

/** One reading of a live worker at a step, with `over` applied. */
export function goodSample(
  step: string,
  tMicros: number,
  over: Partial<OutsideSample> = {}
): OutsideSample {
  return {
    step,
    tMicros,
    workerGroups: 1,
    groupNumber: 1,
    limits: { ...GOOD_LIMITS },
    memoryCurrentBytes: 40 << 20,
    memoryPeakBytes: 48 << 20,
    oomKill: 0,
    cpuUsageMicros: 120_000,
    pidsCurrent: 7,
    workOomKills: 0,
    ...over,
  };
}

/**
 * The planned readings of a case: 200 ms apart; peak memory and CPU grow on one worker and start
 * again on the new worker after the planned loss.
 */
export function goodSamples(id: WorkbookCaseId): OutsideSample[] {
  let base = 0;
  let groupNumber = 1;
  return SAMPLE_PLAN[id].map(([step, fresh], i) => {
    if (fresh) {
      base = i;
      groupNumber++;
    }
    const n = i - base;
    return goodSample(step, 200_000 * (i + 1), {
      groupNumber,
      memoryPeakBytes: (48 + n) << 20,
      cpuUsageMicros: 120_000 + 40_000 * n,
    });
  });
}

/** The event summary of a passing case. A planned loss retires as `connection-closed`. */
export function goodTelemetry(id: WorkbookCaseId): Record<string, number> {
  const t: Record<string, number> = { ...expectedTelemetry(id) };
  t['retired.connection-closed'] = expectedLaunches(id) - 1;
  return t;
}

/** A summary with every key at zero, as a case that never composed records it. */
export function zeroTelemetry(): Telemetry {
  return Object.fromEntries(TELEMETRY_KEYS.map((k) => [k, 0]));
}

/**
 * The worker opens of a passing case: the planned modes, the exact fixture work, and readings
 * below the next outside sample of each worker (a peak of 48 MiB there).
 */
export function goodActivations(id: WorkbookCaseId): Activation[] {
  return ACTIVATION_PLAN[id].map((plan) => ({
    mode: plan.mode,
    work: { ...FIXTURE_OPEN_WORK },
    open: {
      elapsedMs: 40,
      cpuMicros: 60_000,
      peakMemoryBytes: 44 << 20,
      memorySampleCount: 1,
      memoryPeakAtBeginBytes: 30 << 20,
      memoryPeakAtEndBytes: 46 << 20,
      pageFaults: 2_500,
      majorPageFaults: 3,
    },
    views: plan.views,
  }));
}

/** A case record that every check accepts, with `edit` applied. */
export function goodRecord(
  id: WorkbookCaseId,
  edit: Partial<WorkbookCaseRecord> = {}
): WorkbookCaseRecord {
  return {
    case: id,
    preflight: { controllers: ['cpu', 'memory', 'pids'], reaped: 'clean' },
    samples: goodSamples(id),
    exercise: {
      case: id,
      steps: CASE_STEPS[id].map((step) => ({ step, outcome: 'ok' })),
      counts: { ...expectedCounts(id) },
      pass: true,
    },
    fault: null,
    eventsDropped: 0,
    telemetry: goodTelemetry(id),
    activations: goodActivations(id),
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
  records: readonly WorkbookCaseRecord[] = CASE_IDS.map((id) => goodRecord(id))
) {
  const evidence = {
    schema: EVIDENCE_SCHEMA,
    profile: { id: PROFILE_ID, sha256: profileSha256() },
    pins: { ...PINS },
    cases: records,
  };
  return { ...evidence, verdicts: evaluateWorkbookEvidence(evidence, PINS) };
}
