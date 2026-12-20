// The fixed case catalog of the failure harness (server-workbook-calculation task 1.4).
// Sources: design.md section 6 ("Resource limits and failure containment"), validation.md ("Checks
// to add before release", "Size and failure matrix", rows "Process loss" and "Retention", and
// correctness case 9), spec requirement "Bounded resource use" and diagnostics.md, "Local cases and
// expected diagnoses", case 4. ECMA-376 is silent on server resources.
//
// Each case checks two independent parts of one live evidence record:
// - `external`: readings that the harness took from outside the worker group (cgroup files, host
//   listings, the clock of the harness).
// - `supervisor`: codes and counters of the supervisor, from its counters, events and sinks.
// A field that is absent, of the wrong type or outside its range is a gap. A gap never passes.
// The checks return fixed codes and field names only. They never copy a value from the input.
import { LIMITS_PROFILE } from './profile';

export const CASE_IDS = [
  'memory',
  'cpu',
  'cancel-ack',
  'cancel-timeout',
  'queue',
  'second-session',
  'cleanup',
  'refusal',
  'capacity',
] as const;
export type CaseId = (typeof CASE_IDS)[number];

export const GAP_CODES = [
  'evidence-missing',
  'evidence-unreadable',
  'schema-mismatch',
  'profile-unpinned',
  'profile-mismatch',
  'pins-missing',
  'pins-mismatch',
  'tree-dirty',
  'preflight-missing',
  'preflight-mismatch',
  'probe-report-missing',
  'probe-report-unreadable',
  'probe-failed',
  'case-missing',
  'case-repeated',
  'case-unknown',
  'case-skipped',
  'case-failed',
  'field-missing',
  'field-invalid',
  'threshold-exceeded',
  'cause-unproven',
  'diagnostics-missing',
  'diagnostics-incomplete',
  'synthetic-failed',
  'live-evidence-absent',
  'run-unknown',
  'run-missing',
  'reap-unclean',
  'part-unreadable',
  'part-owner',
  'part-case-owner',
  'part-conflict',
  'report-unreadable',
  'report-failed',
] as const;
export type GapCode = (typeof GAP_CODES)[number];

export interface Gap {
  readonly code: GapCode;
  readonly case?: CaseId;
  /** A field name from this module or from `evidence.ts`. Never a value from the input. */
  readonly field?: string;
}

/**
 * Extra time after the 250 ms acknowledgement window in which the group must be gone. The design
 * does not number it. This is a proposed project value for the watchdog tick and the kill write.
 * Measure it in the controlled run. It only tightens.
 */
export const CANCEL_KILL_SLACK_MS = 250;

/** Close cycles of the cleanup case (validation.md, "Retention": 100 repetitions). */
export const CLEANUP_MIN_CYCLES = 100;

/** Smallest reduced hard memory limit of a disposable worker (the isolation floor). */
export const MIN_REDUCED_MEMORY_BYTES = 64 * 1024 * 1024;

/** Executor preflight refusals that show missing hard isolation (`isolation/codes.ts`). */
export const ISOLATION_REFUSALS = [
  'cgroup-unavailable',
  'controllers-missing',
  'envelope-mismatch',
] as const;

/** The durable checkpoints of the capacity case: one for each eviction of its producer. */
export const CAPACITY_CHECKPOINTS = 5;

/**
 * The fixed nonempty edit body of the CPU case (`failure-cases.ts`, `produceCpu`): its echo reply
 * stays unread while the worker spins, so the supervisor holds exactly these reply bytes.
 */
export const HELD_REPLY_BYTES = 256;

/** The second session stays served while the first worker reaches its memory limit. */
export const SECOND_SESSION_FAILURES = ['memory-limit'] as const;

type Rec = Readonly<Record<string, unknown>>;

/** Gaps of one part. `at` names the part in field paths, for example `external.oomKillDelta`. */
class Part {
  readonly gaps: Gap[] = [];
  constructor(
    readonly id: CaseId,
    readonly at: 'external' | 'supervisor',
    readonly rec: Rec | null
  ) {
    if (rec === null) this.gaps.push({ code: 'field-missing', case: id, field: at });
  }
  #gap(code: GapCode, name: string): false {
    this.gaps.push({ code, case: this.id, field: `${this.at}.${name}` });
    return false;
  }
  /** Record a gap and return null: the value is unusable. */
  #none(code: GapCode, name: string): null {
    this.#gap(code, name);
    return null;
  }
  #get(name: string): unknown {
    if (this.rec === null) return undefined;
    return Object.prototype.hasOwnProperty.call(this.rec, name) ? this.rec[name] : undefined;
  }
  /** A safe integer in [min, max], or null after a gap. */
  int(name: string, min = 0, max = Number.MAX_SAFE_INTEGER, over: GapCode = 'field-invalid') {
    if (this.rec === null) return null;
    const v = this.#get(name);
    if (v === undefined) return this.#none('field-missing', name);
    if (typeof v !== 'number' || !Number.isSafeInteger(v) || v < min) {
      return this.#none('field-invalid', name);
    }
    if (v > max) return this.#none(over, name);
    return v;
  }
  /** Exactly this value, or a gap of `code`. */
  is(name: string, expected: string | boolean | number | null, code: GapCode = 'case-failed') {
    if (this.rec === null) return false;
    const v = this.#get(name);
    if (v === undefined) return this.#gap('field-missing', name);
    return v === expected ? true : this.#gap(code, name);
  }
  /** One of the listed strings, or null after a gap. */
  oneOf<T extends string>(name: string, values: readonly T[]): T | null {
    if (this.rec === null) return null;
    const v = this.#get(name);
    if (v === undefined) return this.#none('field-missing', name);
    return typeof v === 'string' && (values as readonly string[]).includes(v)
      ? (v as T)
      : this.#none('case-failed', name);
  }
  fail(name: string, code: GapCode = 'case-failed'): void {
    this.#gap(code, name);
  }
}

export interface CaseParts {
  readonly external: Rec | null;
  readonly supervisor: Rec | null;
}

const P = LIMITS_PROFILE;

/** The checks of each case. Each returns all gaps, not the first one only. */
const CHECKS: Readonly<Record<CaseId, (e: Part, s: Part) => void>> = {
  // A real limit exit. Only an outside `oom_kill` increase proves the cause: a heap exception,
  // a lost process or a pids event alone fails (validation.md, "Checks to add before release").
  memory(e, s) {
    if (e.int('oomKillDelta') === 0) e.fail('oomKillDelta', 'cause-unproven');
    const max = e.int('memoryMaxBytes', MIN_REDUCED_MEMORY_BYTES, P.worker.hardMemoryBytes);
    e.int('swapPeakBytes', 0, P.worker.swapBytes, 'threshold-exceeded');
    if (max !== null) e.int('memoryPeakBytes', 0, max, 'threshold-exceeded');
    s.is('attribution', 'memory-limit', 'cause-unproven');
    s.is('endCause', 'memory-limit', 'cause-unproven');
    s.is('supervisorAlive', true);
    s.is('reservationsReleased', true);
    s.is('acceptedEditsRecovered', true);
    s.is('failedCalculationReplayed', false);
    s.is('publishedFileUnchanged', true);
    s.is('nextJobCause', 'completed');
  },
  // The outside CPU reading reaches the budget, the executor watchdog kills, and the blocked
  // client cannot hold more than the transport bound (spec "Slow client and CPU exhaustion").
  cpu(e, s) {
    const budget = s.int('cpuBudgetMicros', 1, P.time.jobCpuMicros);
    const used = e.int('cpuUsageMicros', 0);
    if (budget !== null && used !== null && used < budget) e.fail('cpuUsageMicros');
    s.is('kill', 'cpu-budget', 'cause-unproven');
    s.is('endCause', 'cpu-limit', 'cause-unproven');
    s.is('readerBlocked', true);
    // The blocked reader left exactly the held edit's reply unread: never more than the transport
    // bound, and never another size, so no other reply can stand for the held one.
    const buffered = s.int(
      'bufferedReplyBytes',
      0,
      P.transport.inFlightBytes,
      'threshold-exceeded'
    );
    if (buffered !== null && buffered !== HELD_REPLY_BYTES) s.fail('bufferedReplyBytes');
    s.is('nextJobCause', 'completed');
  },
  'cancel-ack'(e, s) {
    s.int('cancelAckMs', 0, P.time.cancelAckMs, 'threshold-exceeded');
    s.is('kill', null);
    s.is('endCause', 'cancelled');
    e.is('groupAlive', true);
    s.is('nextJobCause', 'completed');
  },
  // No acknowledgement: the group dies within the window plus the named slack.
  'cancel-timeout'(e, s) {
    s.is('kill', 'cancel-timeout', 'cause-unproven');
    s.oneOf('endCause', ['terminated', 'lost']);
    const after = e.int(
      'terminateAfterMs',
      0,
      P.time.cancelAckMs + CANCEL_KILL_SLACK_MS,
      'threshold-exceeded'
    );
    if (after !== null && after < P.time.cancelAckMs) e.fail('terminateAfterMs');
    e.is('groupGone', true);
    s.is('reservationsReleased', true);
  },
  // Produced by `producer.ts`. Excess edits are refused before the transport reads their body;
  // a calculation queued behind a busy worker expires with its invalidations; a second one joins
  // the one pending run (design section 6, "Calculation queue" and "Expiry of a calculation").
  queue(e, s) {
    s.is('activation', 'new');
    s.is('refusal', 'admission');
    // The ninth edit of one synchronous turn meets the batch limit of its session: no other
    // admission limit can refuse it, since no calculation is pending yet.
    s.is('admission', 'edit-batches');
    e.is('bodyBytesPulled', 0);
    e.is('echoesIntact', P.queue.editBatchesPerSession);
    e.is('heldEditIntact', true);
    e.is('nextEditIntact', true);
    s.is('refusedBegins', 0);
    s.is('refusedSinkCalls', 0);
    // The second calculation of the workbook joins the pending one, and so ends as it ends
    // (expired), or is refused at once for the pending run.
    const pending = s.oneOf('pendingOutcome', ['coalesced', 'workbook-pending']);
    s.is('expiryCause', 'expired');
    s.is('pendingDelivery', true);
    s.is('invalidationsRetained', true);
    if (pending !== null) s.is('joinedCause', pending === 'coalesced' ? 'expired' : 'refused');
    s.is('queuedBegins', 0);
    s.is('heldEditCause', 'completed');
    s.is('nextEditCause', 'completed');
    // The first accepted edit starts at once; the other edits of the batch wait in the queue.
    const queued = s.int('queuedEditsPeak', 0, P.queue.editBatchesPerSession, 'threshold-exceeded');
    if (queued !== null && queued !== P.queue.editBatchesPerSession - 1) s.fail('queuedEditsPeak');
    // Both calculations count while one joins the other; a refused one never counts.
    const requests = s.int(
      'calculationRequestsPeak',
      0,
      P.queue.calculationGlobal,
      'threshold-exceeded'
    );
    if (requests !== null && pending !== null && requests !== (pending === 'coalesced' ? 2 : 1)) {
      s.fail('calculationRequestsPeak');
    }
    e.is('executorReap', 'clean');
    e.is('storeRemoved', true);
  },
  'second-session'(e, s) {
    const failure = s.oneOf('failure', SECOND_SESSION_FAILURES);
    // A memory limit of the first workbook needs the same outside proof as the memory case:
    // an `oom_kill` increase, the group gone, and the limit as both end cause and attribution.
    if (failure === 'memory-limit') {
      if (e.int('oomKillDelta') === 0) e.fail('oomKillDelta', 'cause-unproven');
      e.is('groupGone', true);
      s.is('endCause', 'memory-limit', 'cause-unproven');
      s.is('attribution', 'memory-limit', 'cause-unproven');
      s.is('reservationsReleased', true);
    }
    s.is('otherEditCause', 'completed');
    e.int('otherEditElapsedMs', 0, P.targets.secondSessionEditMs, 'threshold-exceeded');
  },
  // Produced by `producer.ts`: open, edit, cancel and close, 100 times, then close all.
  cleanup(e, s) {
    e.int('cycles', CLEANUP_MIN_CYCLES);
    for (const name of ['leftoverGroups', 'leftoverFiles', 'leftoverHandles', 'slotsInUse']) {
      e.is(name, 0);
    }
    e.is('executorReap', 'clean');
    e.int(
      'supervisorMemoryDeltaBytes',
      0,
      P.targets.supervisorCleanupDeltaBytes,
      'threshold-exceeded'
    );
    for (const name of [
      'residentWorkers',
      'heldSlots',
      'unverifiedCleanups',
      'unconfirmedReclaims',
      'sessionsRetained',
      'storageChargedBytes',
      'activeOperations',
      'jobs',
      'inFlightBytes',
    ]) {
      s.is(name, 0);
    }
  },
  // Produced by `producer.ts`. A namespace without an envelope: the executor refuses at its
  // preflight, composition refuses the unopened executor, and no group of it exists.
  refusal(e, s) {
    e.oneOf('executorRefusal', ISOLATION_REFUSALS);
    e.is('unprovenGroups', 0);
    s.is('executorReady', false);
    s.is('launchRequests', 0);
    s.is('compose', 'executor-not-open');
  },
  // Produced by `producer.ts` (validation.md, correctness case 9; spec "No free worker slot").
  capacity(e, s) {
    s.is('thirdMode', 'new');
    s.is('evictionOrdered', true);
    // Each eviction checkpoints: session 1 for the third activation, one idle session for each of
    // sessions 4 to 6, and one more for the restore of session 1 after session 2 closes.
    s.is('checkpointsDurable', CAPACITY_CHECKPOINTS);
    s.is('busyRefusal', 'capacity');
    s.is('launchesDuringRefusal', 0);
    s.is('fillModes', 'new');
    s.oneOf('seventhRefusal', ['capacity', 'idle-storage-capacity']);
    s.is('launchesForSeventh', 0);
    s.is('idleClose', 'closed');
    s.is('restoreMode', 'restore');
    // Every worker slot was in use: both residents, both workers, both slots and both groups.
    for (const name of ['peakResidents', 'peakResidentWorkers']) {
      const v = s.int(name, 0, P.host.maxWorkers, 'threshold-exceeded');
      if (v !== null && v !== P.host.maxWorkers) s.fail(name);
    }
    for (const name of ['slotsPeak', 'workerGroupsPeak']) {
      const v = e.int(name, 0, P.host.maxWorkers, 'threshold-exceeded');
      if (v !== null && v !== P.host.maxWorkers) e.fail(name);
    }
    // The storage peak holds the two active and the four idle reservations. The producer's
    // residency limits make one active reservation a quarter of the total and one idle a quarter
    // of an active one (`producer.ts`, `PRODUCER_LIMITS`), so the peak is three quarters.
    const total = e.int('storageTotalBytes', 1, P.storage.totalBytes, 'threshold-exceeded');
    const charged =
      total === null ? null : e.int('storageChargedPeakBytes', 0, total, 'threshold-exceeded');
    if (total !== null && charged !== null && charged * 4 !== total * 3) {
      e.fail('storageChargedPeakBytes');
    }
    e.is('executorReap', 'clean');
    e.is('storeRemoved', true);
  },
};

/** Check one case. Both parts are always checked, so every gap is reported. */
export function checkCase(id: CaseId, parts: CaseParts): Gap[] {
  const e = new Part(id, 'external', parts.external);
  const s = new Part(id, 'supervisor', parts.supervisor);
  CHECKS[id](e, s);
  return [...e.gaps, ...s.gaps];
}

/**
 * Cases whose worker is killed or lost during an operation: their worker trace may end early as
 * one interrupted operation (`case-check.ts`, `interruptionGap`), with exact outside proof of the
 * kill for each case. The second-session case is interrupted only by a memory limit of the first
 * workbook.
 */
export const INTERRUPTED_TRACE_CASES: readonly CaseId[] = [
  'memory',
  'cpu',
  'cancel-timeout',
  'second-session',
];

/**
 * Abrupt-loss cases whose worker may leave no worker record at all, so the summary may name
 * `worker-records-absent` (diagnostics.md, "Mark absent worker data unavailable"). The CPU and
 * second-session cases have no such allowance.
 */
export const WORKER_RECORDS_ABSENT_CASES: readonly CaseId[] = ['memory', 'cancel-timeout'];

/** Cases without a supervisor run: their diagnostics must be `null`, never a summary. */
export const NO_DIAGNOSTICS_CASES: readonly CaseId[] = ['refusal'];

/**
 * The live owner of each case: the part file that may give it. `limits-producer` is
 * `producer.ts`. `failure-producer` is the owner of the isolated failure runs (memory, CPU,
 * cancellation and service to a second session); its part uses the same part schema.
 */
export const CASE_OWNERS: Readonly<Record<CaseId, 'limits-producer' | 'failure-producer'>> =
  Object.freeze({
    memory: 'failure-producer',
    cpu: 'failure-producer',
    'cancel-ack': 'failure-producer',
    'cancel-timeout': 'failure-producer',
    queue: 'limits-producer',
    'second-session': 'failure-producer',
    cleanup: 'limits-producer',
    refusal: 'limits-producer',
    capacity: 'limits-producer',
  });
export type CaseOwner = (typeof CASE_OWNERS)[CaseId];

/** The cases that `producer.ts` writes. */
export const PRODUCER_CASES: readonly CaseId[] = CASE_IDS.filter(
  (id) => CASE_OWNERS[id] === 'limits-producer'
);
