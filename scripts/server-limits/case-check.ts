// The per-case and per-part checks of the failure harness (server-workbook-calculation task 1.4).
// They need no probe and no build code, so a study entry can bundle them: this module imports only
// the case catalog, the profile, the JSON helpers and the 8.1 summary reader. `evidence.ts` adds
// the probe reports and the full evidence check on top and re-exports this module.
import {
  type BridgeResult,
  type BridgeSummary,
  readBridgeSummary,
} from '../server-diagnostics/bridge';
import { DIAGNOSTIC_LIMITS } from '../server-diagnostics/catalog';
import {
  type CaseId,
  type Gap,
  CAPACITY_CHECKPOINTS,
  CLEANUP_MIN_CYCLES,
  HELD_REPLY_BYTES,
  INTERRUPTED_TRACE_CASES,
  WORKER_RECORDS_ABSENT_CASES,
  MIN_REDUCED_MEMORY_BYTES,
  NO_DIAGNOSTICS_CASES,
  checkCase,
} from './cases';
import { type Rec, own, rec } from './json';
import { LIMITS_PROFILE } from './profile';

export const EVIDENCE_SCHEMA = 'server-limits-evidence/1';
const WORKER_RECORDS_ABSENT = 'worker-records-absent';
const WORKER_INTERRUPTED = 'worker-interrupted';

const HEX64 = /^[0-9a-f]{64}$/;
export const PIN_FORMATS: Readonly<Record<string, RegExp>> = {
  commit: /^[0-9a-f]{40}$/,
  seccompSha256: HEX64,
  gateBundleSha256: HEX64,
  payloadBundleSha256: HEX64,
  imageId: /^sha256:[0-9a-f]{64}$/,
  node: /^v24\.\d+\.\d+$/,
};

/** The pins that a probe run shares with the live studies: its payload bundle differs. */
export const SHARED_PINS = ['commit', 'seccompSha256', 'imageId', 'node'] as const;

/** A reduced worker `memory.max`: decimal bytes from 64 MiB to the profile hard limit. */
function reducedMemoryOk(text: string): boolean {
  if (!/^[1-9][0-9]{0,15}$/.test(text)) return false;
  const n = Number(text);
  return n >= MIN_REDUCED_MEMORY_BYTES && n <= LIMITS_PROFILE.worker.hardMemoryBytes;
}

const GROUP_FILES = ['memoryMax', 'swapMax', 'cpuMax', 'pidsMax'] as const;
const CONTROLLERS = ['cpu', 'memory', 'pids'] as const;

/** Gaps of a pin record: every pin present and well formed. Used by `merge.ts` too. */
export function pinGaps(pins: Rec | null): Gap[] {
  if (pins === null) return [{ code: 'pins-missing', field: 'pins' }];
  const gaps: Gap[] = [];
  for (const [name, format] of Object.entries(PIN_FORMATS)) {
    const v = own(pins, name);
    if (typeof v !== 'string' || !format.test(v)) {
      gaps.push({ code: 'pins-missing', field: `pins.${name}` });
    }
  }
  return gaps;
}

/**
 * Gaps of a preflight record: the raw text of each group file equals the profile, the executor
 * found every controller and its reap of the namespace was clean. Used by `merge.ts` too.
 *
 * `lowered`: the study ran a disposable worker with a reduced hard memory limit (validation.md,
 * "Process loss"). Its worker `memory.max` may then be any whole number of bytes from 64 MiB up
 * to the profile value. Every other file must still equal the profile.
 */
export function preflightGaps(pre: Rec | null, lowered = false): Gap[] {
  if (pre === null) return [{ code: 'preflight-missing', field: 'preflight' }];
  const gaps: Gap[] = [];
  for (const group of ['parent', 'work', 'worker'] as const) {
    const read = rec(own(pre, group));
    const expected = LIMITS_PROFILE.cgroup[group];
    if (read === null) {
      gaps.push({ code: 'preflight-missing', field: `preflight.${group}` });
      continue;
    }
    for (const file of GROUP_FILES) {
      const v = own(read, file);
      const field = `preflight.${group}.${file}`;
      if (typeof v !== 'string') gaps.push({ code: 'preflight-missing', field });
      else if (lowered && group === 'worker' && file === 'memoryMax') {
        if (!reducedMemoryOk(v)) gaps.push({ code: 'preflight-mismatch', field });
      } else if (v !== expected[file]) gaps.push({ code: 'preflight-mismatch', field });
    }
  }
  const controllers = own(pre, 'controllers');
  if (!Array.isArray(controllers)) {
    gaps.push({ code: 'preflight-missing', field: 'preflight.controllers' });
  } else if (!CONTROLLERS.every((c) => controllers.includes(c))) {
    gaps.push({ code: 'preflight-mismatch', field: 'preflight.controllers' });
  }
  const reaped = own(pre, 'reaped');
  if (reaped === undefined) gaps.push({ code: 'preflight-missing', field: 'preflight.reaped' });
  else if (reaped !== 'clean') gaps.push({ code: 'preflight-mismatch', field: 'preflight.reaped' });
  return gaps;
}

/** Counts of a summary that must be zero, and lists that must be empty, for complete evidence. */
const LOSS_COUNTS = [
  'lostEvents',
  'refusedRecords',
  'unreadableEvents',
  'overflow',
  'unavailableCounters',
  'workerRefused',
  'workerDropped',
  'workerImagesRefused',
] as const;
const ZERO_COUNTS = [...LOSS_COUNTS, 'workerElapsedUnavailable', 'workerInterrupted'] as const;
const EMPTY_LISTS = ['findings', 'failedRules', 'unavailableRules'] as const;
const GiB = 1024 * 1024 * 1024;

/**
 * The evidence that every summary needs, complete or interrupted: declassified, both projections
 * complete, no rule failed or unavailable, nothing lost, refused, unreadable or dropped, every
 * traced operation counted by the supervisor with an elapsed record, and the trace, the retained
 * bytes, the export and the worker memory peak present and inside their bounds.
 */
function summaryBase(s: BridgeSummary): boolean {
  return (
    s.declassified &&
    LOSS_COUNTS.every((k) => s[k] === 0) &&
    s.failedRules.length === 0 &&
    s.unavailableRules.length === 0 &&
    s.projections.supervisor === 'complete' &&
    s.projections.isolation === 'complete' &&
    s.operationsTraced > 0 &&
    s.operationsCounted === s.operationsTraced &&
    s.elapsedRecords === s.operationsTraced &&
    s.supervisorEvents > 0 &&
    s.records >= s.workerRecords + s.supervisorEvents + s.residencyEvents + s.elapsedRecords &&
    s.records <= DIAGNOSTIC_LIMITS.events &&
    s.peakRetainedBytes > 0 &&
    s.peakRetainedBytes <= DIAGNOSTIC_LIMITS.bytes &&
    s.exportBytes > 0 &&
    s.exportBytes <= DIAGNOSTIC_LIMITS.pageBytes &&
    s.memoryPeakMaxBytes !== null &&
    s.memoryPeakMaxBytes > 0 &&
    s.memoryPeakMaxBytes <= GiB
  );
}

/**
 * A complete summary: `summaryBase`, passed and complete, no finding, no unavailable worker
 * elapsed time and no interrupted worker operation.
 *
 * One allowance exists, only for `WORKER_RECORDS_ABSENT_CASES`: the worker of an abrupt loss may leave
 * no worker record at all (diagnostics.md, "Explain invalidation and memory": "Mark absent worker
 * data unavailable"). The summary then names exactly `worker-records-absent`, holds no worker
 * record and no worker elapsed time. Its supervisor trace still counts every operation: the
 * `minMeasured` that the case needs and the one that the loss ended (both of these cases lose a
 * worker in one operation), exactly that many with `exact`. Then it passes. Any other summary
 * measures every traced operation on the worker clock (`workerOpsExact`).
 */
export function summaryComplete(
  s: BridgeSummary,
  recordsAbsentAllowed: boolean,
  minMeasured = 1,
  exact = false
): boolean {
  const common =
    summaryBase(s) &&
    s.pass &&
    s.complete &&
    ZERO_COUNTS.every((k) => s[k] === 0) &&
    EMPTY_LISTS.every((k) => s[k].length === 0);
  if (!common) return false;
  if (
    recordsAbsentAllowed &&
    s.unsupported.length === 1 &&
    s.unsupported[0] === WORKER_RECORDS_ABSENT &&
    s.workerRecords === 0 &&
    s.workerWorkUnits === 0 &&
    s.workerElapsedMeasured === 0
  ) {
    // Missing worker clocks never erase the supervisor's own count: it still traces each
    // operation that the case measures and the one that the loss ended.
    const traced = minMeasured + 1;
    return s.operationsTraced >= traced && (!exact || s.operationsTraced === traced);
  }
  return s.unsupported.length === 0 && workerOpsExact(s, 0, minMeasured, exact);
}

/**
 * The worker operations that each case measures on the worker clock, from the fixed operations
 * of its producer (`failure-cases.ts`, `producer.ts`). A checkpoint and a restore are worker
 * operations too. Fewer means the run did not do what the case needs, whatever the other
 * counters say:
 * - memory: the change, its idle checkpoint, the restore, the check after it, the restore of the
 *   recovery, the check after it and the next edit (the allocation is the interrupted one);
 * - cpu: the held edit whose reply stays unread, and the edit after recovery;
 * - cancel-ack: the cancelled operation, which ends in order, and the next edit;
 * - cancel-timeout: none; its only operation is the interrupted one;
 * - second-session: the warm edit and the edit of the other workbook during the failure;
 * - queue: each accepted edit of the batch, the held upload and the next edit;
 * - capacity: the two stalled calculations, one checkpoint for each of its evictions
 *   (`CAPACITY_CHECKPOINTS`) and the restore of the first session;
 * - cleanup: an edit and a cancelled calculation in each cycle (`minMeasuredOps`).
 * For every case but memory the count is also the most (`EXACT_MEASURED`): its producer runs no
 * other worker operation. No idle checkpoint runs in them: the residency sweep evicts only a
 * session idle for `idleWorkerTimeoutMs`, five minutes in their limits, and each wait of these
 * producers is far shorter. A capacity eviction other than the five fails its case check, and a
 * cleanup cycle opens a new session, so it restores nothing. The memory case lowers the idle
 * period to `MEMORY_CASE_IDLE_MS` so that its first checkpoint runs; a slow outside reading can
 * let a second one run, so its count is only a minimum.
 */
const MIN_MEASURED: Readonly<Record<Exclude<CaseId, 'refusal' | 'cleanup'>, number>> = {
  memory: 7,
  cpu: 2,
  'cancel-ack': 2,
  'cancel-timeout': 0,
  'second-session': 2,
  queue: LIMITS_PROFILE.queue.editBatchesPerSession + 2,
  capacity: 2 + CAPACITY_CHECKPOINTS + 1,
};

/** The cases whose measured worker operations equal `minMeasuredOps` exactly. */
const EXACT_MEASURED: readonly CaseId[] = [
  'cpu',
  'cancel-ack',
  'cancel-timeout',
  'second-session',
  'queue',
  'capacity',
  'cleanup',
];

/** True when the measured worker operations of the case must equal `minMeasuredOps`. */
export function measuredOpsExact(id: CaseId): boolean {
  return EXACT_MEASURED.includes(id);
}

/** The minimum measured worker operations of a case row: for cleanup, two for each cycle (at
 * least `CLEANUP_MIN_CYCLES`). */
export function minMeasuredOps(id: CaseId, row: Rec): number {
  if (id === 'refusal') return 0;
  if (id === 'cleanup') {
    const cycles = own(rec(own(row, 'external')), 'cycles');
    return 2 * Math.max(CLEANUP_MIN_CYCLES, atLeast(cycles, 0) ? cycles : 0);
  }
  return MIN_MEASURED[id];
}

/**
 * The worker operations of a fixed case: every traced operation ran on a worker, so the measured
 * and the `interrupted` operations together are exactly the traced operations, with at least one
 * measured or interrupted, and at least `minMeasured` measured; with `exact`, exactly
 * `minMeasured` measured. Each measured operation has a start and an end record, and an
 * interrupted one only its start. Without work units the worker sends nothing else, so the
 * worker records are exactly that count; with work units they are more.
 */
function workerOpsExact(
  s: BridgeSummary,
  interrupted: 0 | 1,
  minMeasured: number,
  exact: boolean
): boolean {
  const ops = s.workerElapsedMeasured + interrupted;
  const records = 2 * s.workerElapsedMeasured + interrupted;
  return (
    ops > 0 &&
    s.workerElapsedMeasured >= minMeasured &&
    (!exact || s.workerElapsedMeasured === minMeasured) &&
    ops === s.operationsTraced &&
    (s.workerWorkUnits === 0 ? s.workerRecords === records : s.workerRecords > records)
  );
}

// ---- Interrupted traces -------------------------------------------------------------------

export const INTERRUPTION_SCHEMA = 'server-limits-interruption/1';

/**
 * The record of one interrupted worker trace, derived from the bridge result of the case by
 * `describeInterruption`. It holds catalog codes and counts only. The summary alone names the
 * finding codes as a set; this record adds the counts and the end of the interrupted job, so the
 * check can bind the interruption to exactly one operation of the expected job.
 */
export interface Interruption {
  readonly schema: typeof INTERRUPTION_SCHEMA;
  readonly state: 'interrupted';
  /** Every finding of the reconciliation, counted, and the findings past its cap. */
  readonly findings: number;
  readonly moreFindings: number;
  /** Worker operations that a killed or lost operation interrupted (`worker-interrupted`). */
  readonly workerInterrupted: number;
  /** Started, ended jobs whose worker evidence is unavailable, and the jobs past the cap. */
  readonly jobs: number;
  readonly moreJobs: number;
  /** Of the single such job: its admission end cause and the exit that outside records prove. */
  readonly end: string | null;
  readonly provenExit: string | null;
}

const INTERRUPTION_KEYS = [
  'schema',
  'state',
  'findings',
  'moreFindings',
  'workerInterrupted',
  'jobs',
  'moreJobs',
  'end',
  'provenExit',
] as const;

/**
 * The interruption record of a case run, or null when no worker operation was interrupted. A
 * producer stores it beside the summary as the row field `interruption`. With more than one such
 * job, `end` and `provenExit` are null and the check refuses the record.
 */
export function describeInterruption(
  result: Pick<BridgeResult, 'reconciliation'>
): Interruption | null {
  const r = result.reconciliation;
  if (r.totals.workerInterrupted === 0) return null;
  const jobs = r.jobs.filter(
    (j) => j.attempts > 0 && j.end !== null && j.workerEvidence === 'unavailable'
  );
  const one = jobs.length === 1 ? jobs[0] : null;
  return {
    schema: INTERRUPTION_SCHEMA,
    state: 'interrupted',
    findings: r.findings.length,
    moreFindings: r.moreFindings,
    workerInterrupted: r.totals.workerInterrupted,
    jobs: jobs.length,
    moreJobs: r.moreJobs,
    end: one?.end ?? null,
    provenExit: one?.provenExit ?? null,
  };
}

export interface CaseRowParts {
  readonly external: Rec | null;
  readonly supervisor: Rec | null;
}

type Proof = (e: Rec | null, s: Rec | null) => string | null;

/** The first field of `checks` that fails, as `proof.<part>.<field>`, or null. */
function firstFailed(checks: readonly [string, boolean][]): string | null {
  for (const [field, ok] of checks) if (!ok) return `proof.${field}`;
  return null;
}

const atLeast = (v: unknown, min: number): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= min;

/**
 * The interrupted job of each case: the admission end causes that the case accepts, the exit
 * attribution that outside records must prove (`provenExit` of `reconcile.ts`: a memory exit
 * needs an outside memory limit event first; any proven exit needs an outside exit record, which
 * is the death of the worker), and the exact outside proof of the case. The end cause must also
 * equal the case's own `endCause`. Each proof repeats the fields of `checkCase` that make the
 * kill a valid containment, so the binding never depends on a looser case check.
 */
const INTERRUPTED_JOB: Readonly<
  Partial<
    Record<
      CaseId,
      { readonly ends: readonly string[]; readonly exit: string; readonly proof: Proof }
    >
  >
> = {
  memory: {
    ends: ['memory-limit'],
    exit: 'memory-limit',
    proof: (e, s) =>
      firstFailed([
        ['external.oomKillDelta', atLeast(own(e, 'oomKillDelta'), 1)],
        ['supervisor.attribution', own(s, 'attribution') === 'memory-limit'],
        ['supervisor.reservationsReleased', own(s, 'reservationsReleased') === true],
      ]),
  },
  // The outside CPU reading reaches the budget, the executor kill names the budget, the blocked
  // reader stayed blocked with exactly the held reply, and the next job completed.
  cpu: {
    ends: ['cpu-limit'],
    exit: 'cpu-budget',
    proof: (e, s) => {
      const budget = own(s, 'cpuBudgetMicros');
      const used = own(e, 'cpuUsageMicros');
      return firstFailed([
        [
          'supervisor.cpuBudgetMicros',
          atLeast(budget, 1) && budget <= LIMITS_PROFILE.time.jobCpuMicros,
        ],
        ['external.cpuUsageMicros', atLeast(used, 0) && atLeast(budget, 1) && used >= budget],
        ['supervisor.kill', own(s, 'kill') === 'cpu-budget'],
        ['supervisor.readerBlocked', own(s, 'readerBlocked') === true],
        // The fixed held edit body of the producer, exactly (`HELD_REPLY_BYTES`).
        ['supervisor.bufferedReplyBytes', own(s, 'bufferedReplyBytes') === HELD_REPLY_BYTES],
        ['supervisor.nextJobCause', own(s, 'nextJobCause') === 'completed'],
      ]);
    },
  },
  'cancel-timeout': {
    ends: ['terminated', 'lost'],
    exit: 'cancel-timeout',
    proof: (e, s) =>
      firstFailed([
        ['supervisor.kill', own(s, 'kill') === 'cancel-timeout'],
        ['external.groupGone', own(e, 'groupGone') === true],
        ['supervisor.reservationsReleased', own(s, 'reservationsReleased') === true],
      ]),
  },
  // Only a memory limit of the first workbook interrupts this case.
  'second-session': {
    ends: ['memory-limit'],
    exit: 'memory-limit',
    proof: (e, s) =>
      firstFailed([
        ['supervisor.failure', own(s, 'failure') === 'memory-limit'],
        ['supervisor.attribution', own(s, 'attribution') === 'memory-limit'],
        ['external.oomKillDelta', atLeast(own(e, 'oomKillDelta'), 1)],
        ['external.groupGone', own(e, 'groupGone') === true],
        ['supervisor.reservationsReleased', own(s, 'reservationsReleased') === true],
        ['supervisor.otherEditCause', own(s, 'otherEditCause') === 'completed'],
      ]),
  },
};

function readInterruption(value: unknown): Interruption | null {
  const r = rec(value);
  if (r === null || Object.keys(r).length !== INTERRUPTION_KEYS.length) return null;
  if (!INTERRUPTION_KEYS.every((k) => Object.hasOwn(r, k))) return null;
  const count = (k: string) => {
    const v = own(r, k);
    return typeof v === 'number' && Number.isSafeInteger(v) && v >= 0;
  };
  const code = (k: string) => {
    const v = own(r, k);
    return v === null || (typeof v === 'string' && /^[a-z][a-z-]{0,39}$/.test(v));
  };
  if (own(r, 'schema') !== INTERRUPTION_SCHEMA || own(r, 'state') !== 'interrupted') return null;
  if (!['findings', 'moreFindings', 'workerInterrupted', 'jobs', 'moreJobs'].every(count)) {
    return null;
  }
  if (!code('end') || !code('provenExit')) return null;
  return r as unknown as Interruption;
}

/**
 * An interrupted trace (diagnostics.md, "Explain invalidation and memory": "A fault test may pass
 * on external evidence of containment while its interrupted trace remains incomplete"). Accepted
 * only for `INTERRUPTED_TRACE_CASES`, and only when every part holds:
 * - the summary has `summaryBase`, fails and is incomplete, names exactly one finding code,
 *   `worker-interrupted`, no unsupported input, and exactly one interrupted worker operation,
 *   which is also its only unavailable worker elapsed time; every other traced operation is
 *   measured on the worker clock (`workerOpsExact`);
 * - the interruption record counts exactly one finding, nothing past a cap, one interrupted
 *   worker operation and exactly one job without worker evidence;
 * - that job ended with a cause that the case accepts and that equals the case's `endCause`, and
 *   outside records prove its exit: the expected attribution, after its limit event for memory;
 * - the exact outside proof of the case holds (`INTERRUPTED_JOB`): memory and second-session an
 *   `oom_kill` increase with the memory limit as attribution, CPU the outside CPU at the budget
 *   with the budget kill, cancel-timeout the timeout kill with the group gone.
 * The case's own checks (`checkCase`) still apply in full as well.
 * Returns the field of the first failed part, or null when the trace is a valid interruption.
 */
export function interruptionGap(
  id: CaseId,
  s: BridgeSummary,
  value: unknown,
  parts: CaseRowParts,
  minMeasured: number,
  exact = false
): string | null {
  const job = INTERRUPTED_JOB[id];
  if (job === undefined || !INTERRUPTED_TRACE_CASES.includes(id)) return 'case';
  if (
    !summaryBase(s) ||
    s.pass ||
    s.complete ||
    s.findings.length !== 1 ||
    s.findings[0] !== WORKER_INTERRUPTED ||
    s.unsupported.length !== 0 ||
    s.workerInterrupted !== 1 ||
    s.workerElapsedUnavailable !== 1 ||
    !workerOpsExact(s, 1, minMeasured, exact)
  ) {
    return 'summary';
  }
  const r = readInterruption(value);
  if (r === null) return 'interruption';
  if (r.findings !== 1 || r.moreFindings !== 0 || r.workerInterrupted !== 1) return 'interruption';
  if (r.jobs !== 1 || r.moreJobs !== 0) return 'interruption.jobs';
  const endCause = own(parts.supervisor, 'endCause');
  if (r.end === null || !job.ends.includes(r.end) || r.end !== endCause) return 'interruption.end';
  if (r.provenExit !== job.exit) return 'interruption.provenExit';
  return job.proof(parts.external, parts.supervisor);
}

/** The cases whose producer always kills the worker of one job (`failure-cases.ts`). */
export const KILLED_JOB_CASES: readonly CaseId[] = ['cpu', 'second-session'];

/**
 * True when an interruption record proves the killed job of such a case: exactly one interrupted
 * worker operation of exactly one job, whose end is the case's `endCause` and an end that the case
 * accepts, with the exit of the case proven from outside (`INTERRUPTED_JOB`).
 */
export function killedJobProven(id: CaseId, r: Interruption | null, endCause: unknown): boolean {
  const job = INTERRUPTED_JOB[id];
  return (
    job !== undefined &&
    r !== null &&
    r.workerInterrupted === 1 &&
    r.jobs === 1 &&
    r.end !== null &&
    job.ends.includes(r.end) &&
    r.end === endCause &&
    r.provenExit === job.exit
  );
}

/** How the diagnostics of a case stand: complete, a valid interrupted trace, or a gap. */
export type DiagnosticsState = 'complete' | 'interrupted' | 'none' | 'gap';

/**
 * The diagnostic summary of a case, read by the 8.1 reader. Absent or unreadable is
 * `diagnostics-missing`. A complete summary must have no interruption record. A summary short of
 * `summaryComplete` is `diagnostics-incomplete`, unless it is a valid interrupted trace of its
 * case (`interruptionGap`). A case without a supervisor run (`NO_DIAGNOSTICS_CASES`) must record
 * `null` for both.
 */
function checkDiagnostics(id: CaseId, row: Rec, gaps: Gap[]): DiagnosticsState {
  const value = own(row, 'diagnostics');
  const interruption = own(row, 'interruption');
  const noInterruption = interruption === undefined || interruption === null;
  if (NO_DIAGNOSTICS_CASES.includes(id)) {
    if (value !== null || !noInterruption) {
      gaps.push({ code: 'diagnostics-incomplete', case: id });
      return 'gap';
    }
    return 'none';
  }
  const summary =
    value === undefined ? null : readBridgeSummary(value, LIMITS_PROFILE.host.maxWorkers);
  if (summary === null) {
    gaps.push({ code: 'diagnostics-missing', case: id });
    return 'gap';
  }
  const minMeasured = minMeasuredOps(id, row);
  const exact = measuredOpsExact(id);
  if (summaryComplete(summary, WORKER_RECORDS_ABSENT_CASES.includes(id), minMeasured, exact)) {
    // These producers always kill a job in progress. Their step "interruption proven"
    // cannot agree with a trace that says every job completed.
    // A worker clock can cover the allocation too. Its operation still counts in
    // addition to the successful operations before and after the memory limit.
    if (id === 'memory' && summary.operationsTraced < minMeasured + 1) {
      gaps.push({ code: 'diagnostics-incomplete', case: id, field: 'operationsTraced' });
      return 'gap';
    }
    if (noInterruption && !KILLED_JOB_CASES.includes(id)) return 'complete';
    gaps.push({ code: 'diagnostics-incomplete', case: id, field: 'interruption' });
    return 'gap';
  }
  if (!INTERRUPTED_TRACE_CASES.includes(id) || noInterruption) {
    gaps.push({ code: 'diagnostics-incomplete', case: id });
    return 'gap';
  }
  const field = interruptionGap(
    id,
    summary,
    interruption,
    { external: rec(own(row, 'external')), supervisor: rec(own(row, 'supervisor')) },
    minMeasured,
    exact
  );
  if (field === null) return 'interrupted';
  gaps.push({ code: 'diagnostics-incomplete', case: id, field });
  return 'gap';
}

/** The checks and the diagnostics state of one case row. */
export function caseRowCheck(id: CaseId, row: Rec): { gaps: Gap[]; diagnostics: DiagnosticsState } {
  const gaps = checkCase(id, {
    external: rec(own(row, 'external')),
    supervisor: rec(own(row, 'supervisor')),
  });
  const diagnostics = checkDiagnostics(id, row, gaps);
  return { gaps, diagnostics };
}

/** The gaps of one case row: its checks and its diagnostics. Used by `part.ts` too. */
export function caseRowGaps(id: CaseId, row: Rec): Gap[] {
  return caseRowCheck(id, row).gaps;
}

// ---- Launcher guards and reaps --------------------------------------------------------------

/** The guards of `hostGuards` (`host-run.ts`): each must have been true for a probe run. */
export const HOST_GUARDS = [
  'load',
  'cpuPressure',
  'memory',
  'node24',
  'delegated',
  'socket',
] as const;

/** The guards of `studyGuards` (`server-isolation/study.ts`): the host guards and `idle`. */
export const STUDY_GUARDS = [...HOST_GUARDS, 'idle'] as const;

/** The sibling namespaces of one study (`STUDY_SIBLINGS` of `server-isolation/study.ts`). */
export const STUDY_SIBLINGS = ['u'] as const;

/** True when `guards` holds exactly the `names`, each true. */
export function guardsPassed(guards: Rec | null, names: readonly string[]): boolean {
  return (
    guards !== null &&
    Object.keys(guards).length === names.length &&
    names.every((g) => own(guards, g) === true)
  );
}

/** The reap fields of `host-run.ts` that a clean namespace shows, each with its clean value. */
const CLEAN_REAP: Readonly<Record<string, unknown>> = {
  cgroupGone: true,
  unitsLeft: false,
  containersLeft: false,
  imageLeft: false,
  transientLeft: 0,
  clean: true,
};

/**
 * Gaps of one namespace reap of the launcher: every field present with its clean value, and a
 * whole count of removed containers. `clean: true` alone never stands for the fields.
 */
export function reapGaps(r: Rec | null, field: string): Gap[] {
  if (r === null) return [{ code: 'reap-unclean', field }];
  const gaps: Gap[] = [];
  for (const [k, v] of Object.entries(CLEAN_REAP)) {
    if (own(r, k) !== v) gaps.push({ code: 'reap-unclean', field: `${field}.${k}` });
  }
  if (!atLeast(own(r, 'removedContainers'), 0)) {
    gaps.push({ code: 'reap-unclean', field: `${field}.removedContainers` });
  }
  return gaps;
}

/**
 * Gaps of the launcher reap of one study namespace: the namespace itself and exactly its sibling
 * namespaces (`STUDY_SIBLINGS`), each with every clean field (`reapGaps`).
 */
export function studyReapGaps(r: Rec | null, field: string): Gap[] {
  return [...reapGaps(r, field), ...siblingGaps(r, field, true)];
}

/**
 * Gaps of the sibling reaps in a launcher reap: exactly the `STUDY_SIBLINGS`, each clean in every
 * field. With `required` false, a reap without a `siblings` field has none to check (the form
 * of `merge.ts --part`, whose reap file may name the main namespace only).
 */
export function siblingGaps(r: Rec | null, field: string, required: boolean): Gap[] {
  if (!required && r !== null && own(r, 'siblings') === undefined) return [];
  const gaps: Gap[] = [];
  const siblings = rec(own(r, 'siblings'));
  const names = siblings === null ? [] : Object.keys(siblings);
  if (
    siblings === null ||
    names.length !== STUDY_SIBLINGS.length ||
    !STUDY_SIBLINGS.every((s) => names.includes(s))
  ) {
    gaps.push({ code: 'reap-unclean', field: `${field}.siblings` });
  } else {
    for (const s of STUDY_SIBLINGS) gaps.push(...reapGaps(rec(own(siblings, s)), `${field}.${s}`));
  }
  return gaps;
}

// ---- Readings and steps of the failure producer --------------------------------------------

const MAX_STEPS = 32;
/**
 * The steps of each failure case, in order, as `failure-cases.ts` names them. Each is a proof
 * of the run: a list that lacks one, adds one or changes their order is a gap, so a shortened
 * run can never pass. A change of the producer's steps needs the same change here.
 */
const REQUIRED_STEPS: Readonly<Partial<Record<CaseId, readonly string[]>>> = {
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
 * The exact number of worker group readings of each failure case: one `limitsChecked` call for
 * each group that its producer checks (`failure-cases.ts`). The second session runs two workers,
 * and both must show the limits. Every other case checks the group of its one opened worker:
 * memory the restored worker, the others the new worker. A second reading is a gap.
 */
const OBSERVED_GROUPS: Readonly<Partial<Record<CaseId, number>>> = { 'second-session': 2 };
const observedGroups = (id: CaseId): number => OBSERVED_GROUPS[id] ?? 1;
const STEP_NAME = /^[A-Za-z0-9][A-Za-z0-9 _-]{0,63}$/;
const LIMIT_KEYS = [
  'memoryMaxBytes',
  'swapMaxBytes',
  'cpuQuotaMicros',
  'cpuPeriodMicros',
  'pidsMax',
] as const;

/** The worker group limits that a preflight names, as numbers, or null when unreadable. */
function preflightWorkerLimits(
  pre: Rec | null
): Record<(typeof LIMIT_KEYS)[number], number> | null {
  const w = rec(own(pre, 'worker'));
  const num = (v: unknown) =>
    typeof v === 'string' && /^(0|[1-9][0-9]{0,15})$/.test(v) ? Number(v) : null;
  const cpu = own(w, 'cpuMax');
  const m = typeof cpu === 'string' ? /^([1-9][0-9]{0,9}) ([1-9][0-9]{0,9})$/.exec(cpu) : null;
  const limits = {
    memoryMaxBytes: num(own(w, 'memoryMax')),
    swapMaxBytes: num(own(w, 'swapMax')),
    cpuQuotaMicros: m === null ? null : Number(m[1]),
    cpuPeriodMicros: m === null ? null : Number(m[2]),
    pidsMax: num(own(w, 'pidsMax')),
  };
  return LIMIT_KEYS.every((k) => limits[k] !== null)
    ? (limits as Record<(typeof LIMIT_KEYS)[number], number>)
    : null;
}

/**
 * The gaps of one row of the failure producer against the preflight of its run. That producer
 * runs disposable workers with a reduced hard memory limit and records, for each case, the fixed
 * steps of its run and the limits of each worker group that it read from outside. Every step must
 * pass. Every reading (one per checked worker group: exactly two for the second session, else
 * exactly one) must equal the worker limits of the preflight exactly, and the memory case's own limit reading must name the same
 * memory limit. A row whose outcome says `pass` while a step failed, a reading that is missing or
 * contradicts the preflight, or a run without a preflight is a gap.
 */
export function producerRowGaps(id: CaseId, row: Rec, preflight: Rec | null): Gap[] {
  const gaps: Gap[] = [];
  const steps = own(row, 'steps');
  if (steps === undefined) gaps.push({ code: 'field-missing', case: id, field: 'steps' });
  else if (
    !Array.isArray(steps) ||
    steps.length === 0 ||
    steps.length > MAX_STEPS ||
    !steps.every((x) => {
      const r = rec(x);
      const name = own(r, 'name');
      return (
        r !== null &&
        Object.keys(r).length === 2 &&
        typeof name === 'string' &&
        STEP_NAME.test(name) &&
        typeof own(r, 'pass') === 'boolean'
      );
    })
  ) {
    gaps.push({ code: 'field-invalid', case: id, field: 'steps' });
  } else {
    const required = REQUIRED_STEPS[id] ?? [];
    if (
      steps.length !== required.length ||
      !steps.every((x, i) => own(rec(x), 'name') === required[i])
    ) {
      gaps.push({ code: 'case-failed', case: id, field: 'steps.names' });
    }
    steps.forEach((x, i) => {
      if (own(rec(x), 'pass') !== true)
        gaps.push({ code: 'case-failed', case: id, field: `steps.${i}` });
    });
  }
  const limits = preflightWorkerLimits(preflight);
  if (limits === null) {
    gaps.push({ code: 'preflight-missing', case: id, field: 'preflight.worker' });
    return gaps;
  }
  const observed = own(row, 'observedLimits');
  if (observed === undefined) {
    gaps.push({ code: 'field-missing', case: id, field: 'observedLimits' });
  } else if (!Array.isArray(observed) || observed.length !== observedGroups(id)) {
    gaps.push({ code: 'field-invalid', case: id, field: 'observedLimits' });
  } else {
    observed.forEach((x, i) => {
      const r = rec(x);
      if (r === null || Object.keys(r).length !== LIMIT_KEYS.length) {
        gaps.push({ code: 'field-invalid', case: id, field: `observedLimits.${i}` });
        return;
      }
      for (const k of LIMIT_KEYS) {
        if (own(r, k) !== limits[k]) {
          gaps.push({ code: 'preflight-mismatch', case: id, field: `observedLimits.${i}.${k}` });
        }
      }
    });
  }
  // No worker of this producer can hold more than its lowered memory limit.
  const peak = own(rec(own(row, 'diagnostics')), 'memoryPeakMaxBytes');
  if (typeof peak === 'number' && peak > limits.memoryMaxBytes) {
    gaps.push({ code: 'preflight-mismatch', case: id, field: 'diagnostics.memoryPeakMaxBytes' });
  }
  if (
    id === 'memory' &&
    own(rec(own(row, 'external')), 'memoryMaxBytes') !== limits.memoryMaxBytes
  ) {
    gaps.push({ code: 'preflight-mismatch', case: id, field: 'external.memoryMaxBytes' });
  }
  return gaps;
}
