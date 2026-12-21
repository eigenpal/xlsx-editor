// Synthetic evidence for the unit tests of the failure harness. Test-only: every value is
// generated here, and these sample pins never reach a live run. The probe rows come from
// `PROBE_CASES` of `live-probe.ts`, so a change of the probe catalog needs no edit here; the
// diagnostic summary and meter of the last probe row follow the probe's own test.
import { PROBE_CASES } from '../server-isolation/live-probe';
import { CASE_IDS, CASE_OWNERS, type CaseId, HELD_REPLY_BYTES } from './cases';
import { EVIDENCE_SCHEMA, INTERRUPTION_SCHEMA } from './case-check';
import type { JsonRead } from './json';
import { LIMITS_PROFILE as P, PROFILE_ID, profileSha256 } from './profile';

export const COMMIT = 'a'.repeat(40);

type Mutable = Record<string, unknown>;

export function samplePins(): Mutable {
  return {
    commit: COMMIT,
    seccompSha256: 'b'.repeat(64),
    gateBundleSha256: 'c'.repeat(64),
    payloadBundleSha256: 'd'.repeat(64),
    imageId: `sha256:${'e'.repeat(64)}`,
    node: 'v24.11.1',
  };
}

export function samplePreflight(): Mutable {
  return {
    parent: { ...P.cgroup.parent },
    work: { ...P.cgroup.work },
    worker: { ...P.cgroup.worker },
    controllers: ['cpu', 'memory', 'pids'],
    reaped: 'clean',
  };
}

/** A complete summary in the shape that `readBridgeSummary` accepts. */
export function completeSummary(operations = 6, workerRecords = 12, units = 0): Mutable {
  return {
    pass: true,
    complete: true,
    declassified: true,
    findings: [],
    failedRules: [],
    unavailableRules: [],
    unsupported: [],
    projections: { isolation: 'complete', supervisor: 'complete' },
    unavailableCounters: 0,
    // The trace holds at least the worker, supervisor, residency and elapsed records.
    records: Math.max(80, workerRecords + 23 + 9 + operations + 30),
    lostEvents: 0,
    refusedRecords: 0,
    peakRetainedBytes: 20000,
    supervisorEvents: 23,
    residencyEvents: 9,
    unreadableEvents: 0,
    overflow: 0,
    operationsTraced: operations,
    operationsCounted: operations,
    elapsedRecords: operations,
    memoryPeakMaxBytes: 16384,
    workerRecords,
    workerRefused: 0,
    workerDropped: 0,
    workerImagesRefused: 0,
    workerElapsedMeasured: operations,
    workerElapsedUnavailable: 0,
    workerInterrupted: 0,
    workerWorkUnits: units,
    exportBytes: 18000,
  };
}

/**
 * The summary of a valid interrupted trace: `measured` operations measured on the worker clock
 * (seven by default, the memory minimum), each with a start and an end record, and one more interrupted by a killed
 * operation, with only its start record. So it fails and is incomplete with one finding.
 */
export function interruptedSummary(measured = 7): Mutable {
  return {
    ...completeSummary(measured + 1, 2 * measured + 1),
    pass: false,
    complete: false,
    findings: ['worker-interrupted'],
    workerElapsedMeasured: measured,
    workerElapsedUnavailable: 1,
    workerInterrupted: 1,
  };
}

/** The interruption record of that trace, for a job with `end` and an exit proven from outside. */
export function interruptionRecord(end: string, provenExit: string): Mutable {
  return {
    schema: INTERRUPTION_SCHEMA,
    state: 'interrupted',
    findings: 1,
    moreFindings: 0,
    workerInterrupted: 1,
    jobs: 1,
    moreJobs: 0,
    end,
    provenExit,
  };
}

/** The parts of each case in a complete, passing record. */
export function passingParts(): Record<CaseId, { external: Mutable; supervisor: Mutable }> {
  return {
    memory: {
      external: {
        oomKillDelta: 1,
        memoryMaxBytes: 256 * 1024 * 1024,
        memoryPeakBytes: 256 * 1024 * 1024,
        swapPeakBytes: 0,
      },
      supervisor: {
        attribution: 'memory-limit',
        endCause: 'memory-limit',
        supervisorAlive: true,
        reservationsReleased: true,
        acceptedEditsRecovered: true,
        failedCalculationReplayed: false,
        publishedFileUnchanged: true,
        nextJobCause: 'completed',
      },
    },
    cpu: {
      external: { cpuUsageMicros: P.time.jobCpuMicros + 40_000 },
      supervisor: {
        cpuBudgetMicros: P.time.jobCpuMicros,
        kill: 'cpu-budget',
        endCause: 'cpu-limit',
        readerBlocked: true,
        bufferedReplyBytes: HELD_REPLY_BYTES,
        nextJobCause: 'completed',
      },
    },
    'cancel-ack': {
      external: { groupAlive: true },
      supervisor: { cancelAckMs: 12, kill: null, endCause: 'cancelled', nextJobCause: 'completed' },
    },
    'cancel-timeout': {
      external: { terminateAfterMs: 300, groupGone: true },
      supervisor: { kill: 'cancel-timeout', endCause: 'terminated', reservationsReleased: true },
    },
    queue: {
      external: {
        bodyBytesPulled: 0,
        echoesIntact: P.queue.editBatchesPerSession,
        heldEditIntact: true,
        nextEditIntact: true,
        executorReap: 'clean',
        storeRemoved: true,
      },
      supervisor: {
        activation: 'new',
        refusal: 'admission',
        admission: 'edit-batches',
        refusedBegins: 0,
        refusedSinkCalls: 0,
        pendingOutcome: 'coalesced',
        expiryCause: 'expired',
        pendingDelivery: true,
        invalidationsRetained: true,
        joinedCause: 'expired',
        queuedBegins: 0,
        heldEditCause: 'completed',
        nextEditCause: 'completed',
        queuedEditsPeak: 7,
        calculationRequestsPeak: 2,
      },
    },
    'second-session': {
      external: { otherEditElapsedMs: 180, oomKillDelta: 1, groupGone: true },
      supervisor: {
        failure: 'memory-limit',
        endCause: 'memory-limit',
        attribution: 'memory-limit',
        reservationsReleased: true,
        otherEditCause: 'completed',
      },
    },
    cleanup: {
      external: {
        cycles: 100,
        leftoverGroups: 0,
        leftoverFiles: 0,
        leftoverHandles: 0,
        slotsInUse: 0,
        executorReap: 'clean',
        supervisorMemoryDeltaBytes: 4 * 1024 * 1024,
      },
      supervisor: {
        residentWorkers: 0,
        heldSlots: 0,
        unverifiedCleanups: 0,
        unconfirmedReclaims: 0,
        sessionsRetained: 0,
        storageChargedBytes: 0,
        activeOperations: 0,
        jobs: 0,
        inFlightBytes: 0,
      },
    },
    refusal: {
      external: { executorRefusal: 'envelope-mismatch', unprovenGroups: 0 },
      supervisor: { executorReady: false, launchRequests: 0, compose: 'executor-not-open' },
    },
    capacity: {
      external: {
        slotsPeak: 2,
        workerGroupsPeak: 2,
        storageTotalBytes: 4 * 1024 * 1024,
        storageChargedPeakBytes: 3 * 1024 * 1024,
        executorReap: 'clean',
        storeRemoved: true,
      },
      supervisor: {
        thirdMode: 'new',
        evictionOrdered: true,
        checkpointsDurable: 5,
        busyRefusal: 'capacity',
        launchesDuringRefusal: 0,
        fillModes: 'new',
        seventhRefusal: 'capacity',
        launchesForSeventh: 0,
        idleClose: 'closed',
        restoreMode: 'restore',
        peakResidents: 2,
        peakResidentWorkers: 2,
      },
    },
  };
}

/** The reduced hard memory limit of the failure producer's disposable workers. */
export const LOWERED_MEMORY_BYTES = 256 * 1024 * 1024;

/** The preflight of the failure producer: the design profile with the lowered worker memory. */
export function loweredPreflight(): Mutable {
  const pre = samplePreflight();
  return {
    ...pre,
    worker: { ...(pre.worker as Mutable), memoryMax: String(LOWERED_MEMORY_BYTES) },
  };
}

/** One outside reading of a lowered worker group: the limits of `loweredPreflight`. */
export function loweredReading(): Mutable {
  const [quota, period] = P.cgroup.worker.cpuMax.split(' ').map(Number);
  return {
    memoryMaxBytes: LOWERED_MEMORY_BYTES,
    swapMaxBytes: 0,
    cpuQuotaMicros: quota,
    cpuPeriodMicros: period,
    pidsMax: Number(P.cgroup.worker.pidsMax),
  };
}

/**
 * The steps of each failure case as the producer (`failure-cases.ts`) records them. Written out
 * here on purpose, apart from the checker's own list, so a test compares two sources.
 */
const PRODUCER_STEPS: Readonly<Partial<Record<CaseId, readonly string[]>>> = {
  memory: [
    'sentinel intact before',
    'open new',
    'change applied',
    'idle checkpoint durable',
    'restore',
    'restored change verified',
    'limits checked',
    'failed operation identified',
    'edits echoed exactly',
  ],
  cpu: [
    'open new',
    'limits checked',
    'held edit completed',
    'one worker group',
    'unread reply bounded',
    'unread reply released after termination',
    'recover',
    'interruption proven',
    'edits echoed exactly',
  ],
  'cancel-ack': [
    'open new',
    'limits checked',
    'operation began',
    'cancel sent',
    'edits echoed exactly',
  ],
  'cancel-timeout': [
    'open new',
    'limits checked',
    'operation began',
    'cancel sent',
    'blocking branch bounded',
  ],
  'second-session': [
    'open both',
    'limits checked',
    'warm edit',
    'failure began',
    'edit during failure',
    'other group kept',
    'outside oom_kill rose',
    'failure causes agree',
    'A released',
    'failure is a listed failure',
    'interruption proven',
    'edits echoed exactly',
  ],
};

/**
 * The operations of each case in a passing record, as its producer runs them. A complete trace
 * measures each on the worker clock. An interrupted trace measures these and adds the one killed
 * operation, with its interruption record:
 * - memory: seven measured and the killed allocation, as live runs traced them (its idle
 *   checkpoints can vary, so seven is the minimum, not the only valid count);
 * - cpu: the held edit and the recovered edit, and the killed spin (exactly two measured);
 * - cancel-ack: the cancelled calculation and the next edit, complete (exactly two);
 * - cancel-timeout: only the killed blocking calculation (exactly none measured);
 * - second-session: the warm edit and the edit of the other workbook, and the killed
 *   allocation (exactly two measured);
 * - queue: the eight accepted edits, the held edit and the next edit (exactly ten);
 * - capacity: two stalls, five eviction checkpoints and one restore (exactly eight);
 * - cleanup: an edit and a cancelled calculation in each of 100 cycles (exactly 200).
 */
const CASE_OPERATIONS: Readonly<Partial<Record<CaseId, number>>> = {
  'cancel-ack': 2,
  queue: 10,
  capacity: 8,
  cleanup: 200,
};
const INTERRUPTED_ROWS: Readonly<
  Partial<Record<CaseId, { measured: number; end: string; exit: string }>>
> = {
  memory: { measured: 7, end: 'memory-limit', exit: 'memory-limit' },
  cpu: { measured: 2, end: 'cpu-limit', exit: 'cpu-budget' },
  'cancel-timeout': { measured: 0, end: 'terminated', exit: 'cancel-timeout' },
  'second-session': { measured: 2, end: 'memory-limit', exit: 'memory-limit' },
};

function caseRow(id: CaseId, p: { external: Mutable; supervisor: Mutable }): Mutable {
  const interrupted = INTERRUPTED_ROWS[id];
  return {
    id,
    outcome: 'pass',
    external: p.external,
    supervisor: p.supervisor,
    diagnostics:
      id === 'refusal'
        ? null
        : completeSummary(CASE_OPERATIONS[id] ?? 6, 2 * (CASE_OPERATIONS[id] ?? 6)),
    ...(interrupted !== undefined
      ? {
          diagnostics: interruptedSummary(interrupted.measured),
          interruption: interruptionRecord(interrupted.end, interrupted.exit),
        }
      : {}),
    // The failure producer also records its steps and its outside readings of each worker group.
    ...(CASE_OWNERS[id] === 'failure-producer'
      ? {
          steps: (PRODUCER_STEPS[id] ?? []).map((name) => ({ name, pass: true })),
          observedLimits:
            id === 'second-session' ? [loweredReading(), loweredReading()] : [loweredReading()],
        }
      : {}),
  };
}

/** A complete, accepted evidence object. Tests change one part to make each control. */
export function validEvidence(): Mutable {
  const parts = passingParts();
  return {
    schema: EVIDENCE_SCHEMA,
    profile: { id: PROFILE_ID, sha256: profileSha256() },
    pins: samplePins(),
    preflight: samplePreflight(),
    runs: [...new Set(Object.values(CASE_OWNERS))].map((owner) => ({
      owner,
      reapClean: true,
      supervisorReap: 'clean',
      ...(owner === 'failure-producer' ? { preflight: loweredPreflight() } : {}),
    })),
    cases: (Object.entries(parts) as [CaseId, { external: Mutable; supervisor: Mutable }][]).map(
      ([id, p]) => caseRow(id, p)
    ),
  };
}

/** One passing part of an owner, with its cases only. */
export function validPart(owner: 'limits-producer' | 'failure-producer'): Mutable {
  const parts = passingParts();
  const ids = (Object.keys(parts) as CaseId[]).filter((id) => CASE_OWNERS[id] === owner);
  const pins = samplePins();
  return {
    schema: EVIDENCE_SCHEMA,
    owner,
    profile: { id: PROFILE_ID, sha256: profileSha256() },
    pins,
    pinCheck: Object.fromEntries(Object.keys(pins).map((k) => [k, 'match'])),
    supervisorReap: 'clean',
    preflight: owner === 'limits-producer' ? samplePreflight() : loweredPreflight(),
    cases: ids.map((id) => caseRow(id, parts[id])),
  };
}

/** One passing probe report of `live-probe.ts`, with the 8.1 summary and meter on the last row. */
export function probeReport(payload: keyof typeof PROBE_CASES): Mutable {
  const names = PROBE_CASES[payload];
  const cases: Mutable[] = names.map((name) => ({ case: name, pass: true }));
  if (payload !== 'test') {
    const counted = names.includes('counted work');
    const operations = counted ? 7 : 6;
    const records = operations * 2 + (counted ? 10 : 0);
    cases[cases.length - 1] = {
      ...cases[cases.length - 1],
      meter: { accepted: records, dropped: 0, callbackErrors: 0 },
      diagnostics: completeSummary(operations, records, counted ? 100_000 : 0),
    };
  }
  return {
    namespace: 'fresh',
    payload,
    supervisorExit: 0,
    results: 'read',
    pins: samplePins(),
    cases,
    check: {
      ok: true,
      reason: null,
      passed: names.length,
      total: names.length,
      expected: names.length,
    },
    passed: names.length,
    total: names.length,
    storeRemoved: true,
    guards: {
      load: true,
      cpuPressure: true,
      memory: true,
      node24: true,
      delegated: true,
      socket: true,
    },
    reap: { ...cleanReap(), removedContainers: 1 },
  };
}

export function probeReads(): JsonRead[] {
  return (['test', 'echo', 'synthetic'] as const).map((p) => ({ ok: true, value: probeReport(p) }));
}

export function context(
  over: Partial<{
    expectedCommit: string | null;
    treeDirty: boolean;
    probeReports: JsonRead[];
  }> = {}
) {
  return { expectedCommit: COMMIT, treeDirty: false, probeReports: probeReads(), ...over };
}

/** The evidence file of one limits study: the header and the two owner parts. Test-only. */
export function studyEvidence(): Mutable {
  return {
    schema: EVIDENCE_SCHEMA,
    profile: { id: PROFILE_ID, sha256: profileSha256() },
    pins: samplePins(),
    parts: [validPart('limits-producer'), validPart('failure-producer')],
  };
}

/** One clean namespace reap of the launcher. */
export function cleanReap(): Mutable {
  return {
    removedContainers: 0,
    cgroupGone: true,
    unitsLeft: false,
    containersLeft: false,
    imageLeft: false,
    transientLeft: 0,
    clean: true,
  };
}

/** The launcher reap of one study namespace: clean, with its `u` sibling clean too. */
export function studyReap(): Mutable {
  return { ...cleanReap(), removedContainers: 3, siblings: { u: cleanReap() } };
}

/** The launcher `report.json` of a passing limits study, in the shape of `host-run.ts`. */
export function launcherReport(): Mutable {
  const n = CASE_IDS.length;
  return {
    namespace: 'fresh',
    kind: 'limits',
    cases: CASE_IDS.map((id) => ({ case: id, pass: true })),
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
    pins: samplePins(),
    supervisorExit: 0,
    results: 'read',
    check: { ok: true, reason: null, passed: n, total: n, expected: n },
    passed: n,
    total: n,
    evidence: 'read',
    storeRemoved: true,
    reap: studyReap(),
    unexpectedOutputs: 0,
  };
}
