// The owner evidence of a supervisor run
// (`openspec/changes/server-workbook-calculation/diagnostics.md`, "Account for each boundary" and
// "Correlation without authority"; task 8.1). Test-side only.
//
// `ownerEvidence` reads the owner counters (`WorkbookSupervisor.counters()`) and the admission job
// records (`WorkbookSupervisor.records()`) without trusting their shape, and gives them to the
// reconciliation (`ReconcileOptions.owner`). Each field is read once inside a guard. An unreadable
// count is null, never zero. The job records are mapped to the run-local ordinals of the trace
// with `peek`: a raw identity never leaves this module, and one that the trace never mapped
// becomes null. Call it before the recorder closes its namespace.
//
// Use: give the recorder a namespace (`createRecorder({ namespace, ... })`), then
// `reconcile(collect(recorder), { owner: ownerEvidence(counters, records, namespace) })`.

import type { EventKind } from './catalog.ts';
import {
  ADMISSION_RECORDS_MAX,
  END_CAUSES,
  JOB_PHASES,
  OPERATION_ENDS,
  RETIRE_CAUSES,
} from './codes.ts';
import { isPositiveId, type RunNamespace } from './namespace.ts';
import type { OwnerCount, OwnerEvidence, OwnerJob } from './reconcile.ts';

const isCount = (v: unknown): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= 0;

/** Reads `path` of `value` without trusting the shape: undefined for anything unreadable. */
function at(value: unknown, ...path: string[]): unknown {
  try {
    let v = value;
    for (const key of path) {
      if (v === null || typeof v !== 'object') return undefined;
      v = (v as Record<string, unknown>)[key];
    }
    return v;
  } catch {
    return undefined;
  }
}

/** The sum of the counts of a record, or null when one is not a count or the sum overflows. */
function sumCounts(record: unknown): number | null {
  try {
    if (record === null || typeof record !== 'object') return null;
    let total = 0;
    for (const v of Object.values(record)) {
      if (!isCount(v)) return null;
      total += v;
    }
    return Number.isSafeInteger(total) ? total : null;
  } catch {
    return null;
  }
}

/**
 * The owner evidence of a run: the owner counters that move with exactly one event each, next to
 * the record that the sinks write for that event.
 * - Supervisor (`supervisor.ts`, `telemetry.ts`): `jobsEnded` with `job-ended` (`end`),
 *   `preemptions` with `preempted` (`preempt`), each retire cause with `worker-retired`
 *   (`retire` of that code), and each operation end with `operation-ended` (`operation-end` of
 *   that code).
 * - Residency (`residency/manager.ts`): `diagnosticEvents`, the events that the event gate
 *   passed to its sink, with every `residency-step`. Then the steps that move with one counter
 *   each: `launches` with `launch-begin`, `evictionsStarted` with `evict-begin`, `workerLosses`
 *   with `worker-lost`, `savesQueued` with `save-queued`, `savesGranted` with `save-acquired`, and
 *   the refusals with `refused`. The gate never delivers a `reentrant` refusal: the owner refuses
 *   it while the sink runs.
 * - Writer (`telemetry.ts`): `journalAppends` with `journal-appended` (`journal-append`), each
 *   answer counter with `writer-answered` (`edit-receipt` of that code), `saves` and `savesSaved`
 *   with `save-ended` (`save-copy`, and of code `saved`), and `replays` with `writer-replayed`
 *   (`writer-replay`).
 * - Undelivered: the supervisor's `observerFailures` and residency's `diagnosticFailures`.
 * - Workers: the supervisor's `launches` less `launchRefused` (the workers that it created), and
 *   its `residents` gauge (the workers not yet retired).
 */
export function ownerEvidence(
  counters: unknown,
  records: unknown,
  namespace: Pick<RunNamespace, 'peek'>
): OwnerEvidence {
  const count = (v: unknown): number | null => (isCount(v) ? v : null);
  const residency = (key: string): number | null => count(at(counters, 'residency', key));
  const supervisor = (key: string): number | null =>
    count(at(counters, 'supervisor', 'events', key));
  const of = (kind: EventKind, code: string | null, n: number | null): OwnerCount =>
    Object.freeze({ kind, code, count: n });
  const refusals = sumCounts(at(counters, 'residency', 'refusals'));
  const reentrantRaw = at(counters, 'residency', 'refusals', 'reentrant');
  const reentrant = reentrantRaw === undefined ? 0 : count(reentrantRaw);
  const observer = supervisor('observerFailures');
  const diagnostic = residency('diagnosticFailures');
  const launches = supervisor('launches');
  const launchRefused = supervisor('launchRefused');
  const jobs = ownerJobs(records, namespace);
  return Object.freeze({
    counts: Object.freeze([
      of('end', null, supervisor('jobsEnded')),
      of('preempt', null, supervisor('preemptions')),
      ...perCode('retire', RETIRE_CAUSES, at(counters, 'supervisor', 'retires')),
      ...perCode('operation-end', OPERATION_ENDS, at(counters, 'supervisor', 'operationEnds')),
      // The writer counters move with one writer event each (`telemetry.ts`, `emit`).
      of('workbook-open', null, supervisor('opens')),
      of('writer-checkpoint', 'durable', supervisor('checkpointsDurable')),
      of('writer-checkpoint', 'failed', supervisor('checkpointsFailed')),
      of('write-attempt', null, supervisor('writeAttempts')),
      of('write-stopped', null, supervisor('writesStopped')),
      of('journal-effect', null, supervisor('journalAppends')),
      of('copy-delivery', null, supervisor('deliveriesEnded')),
      of('copy-release', null, supervisor('deliveriesEnded')),
      of('copy-delivery', 'delivered', supervisor('deliveredCopies')),
      of('save-meta', null, supervisor('savesSaved')),
      of('replay-commands', null, supervisor('replayedCommands')),
      of('journal-append', null, supervisor('journalAppends')),
      of('edit-receipt', 'accepted', supervisor('writesAccepted')),
      of('edit-receipt', 'no-op', supervisor('writesNoOp')),
      of('edit-receipt', 'duplicate', supervisor('writesDuplicate')),
      of('edit-receipt', 'refused', supervisor('writesRefused')),
      of('save-copy', null, supervisor('saves')),
      of('save-copy', 'saved', supervisor('savesSaved')),
      of('writer-replay', null, supervisor('replays')),
      of('residency-step', null, residency('diagnosticEvents')),
      of('residency-step', 'launch-begin', residency('launches')),
      of('residency-step', 'evict-begin', residency('evictionsStarted')),
      of('residency-step', 'worker-lost', residency('workerLosses')),
      of('residency-step', 'worker-discarded', residency('workerDiscards')),
      of('residency-step', 'save-queued', residency('savesQueued')),
      of('residency-step', 'save-acquired', residency('savesGranted')),
      of(
        'residency-step',
        'refused',
        refusals === null || reentrant === null || reentrant > refusals
          ? null
          : refusals - reentrant
      ),
    ]),
    undelivered: observer === null || diagnostic === null ? null : safeSum(observer, diagnostic),
    launched:
      launches === null || launchRefused === null || launchRefused > launches
        ? null
        : launches - launchRefused,
    residents: count(at(counters, 'supervisor', 'residents')),
    jobs: jobs === null ? null : jobs.list,
    jobsFull: jobs !== null && jobs.full,
  });
}

/**
 * One count for each code of a closed record of counts: the records of `kind` with that code.
 * A record that is unreadable, or that has a key outside `codes`, makes every count unavailable.
 */
function perCode(kind: EventKind, codes: readonly string[], record: unknown): OwnerCount[] {
  const unavailable = [Object.freeze({ kind, code: null, count: null })];
  try {
    if (record === null || typeof record !== 'object') return unavailable;
    const keys = Object.keys(record);
    if (keys.some((k) => !codes.includes(k))) return unavailable;
    return codes.map((code) => {
      const v = keys.includes(code) ? (record as Record<string, unknown>)[code] : 0;
      return Object.freeze({ kind, code, count: isCount(v) ? v : null });
    });
  } catch {
    return unavailable;
  }
}

/** A sum of two counts, or null when it is not safe. */
function safeSum(a: number, b: number): number | null {
  return a > Number.MAX_SAFE_INTEGER - b ? null : a + b;
}

/**
 * The largest attempt number that a job record may carry. The attempt of a record is the
 * owner's count of tries of one input (1 is the first try), bounded by the admission limit
 * `attemptsPerJob`: a count, never an identity. A larger value refuses the list.
 */
export const OWNER_ATTEMPTS_MAX = 64;

/**
 * The admission job records (`JobRecord`) as run-local ordinals, or null when the list or any
 * record is unreadable. Each field is read once. A raw job never leaves this function: one that
 * the trace never mapped becomes null. The attempt is mapped like the trace maps it, and its
 * verified number is kept apart (`attemptNumber`): a retry has its own job ordinal. Its input budget can reset.
 */
function ownerJobs(
  records: unknown,
  namespace: Pick<RunNamespace, 'peek'>
): { list: readonly OwnerJob[]; full: boolean } | null {
  try {
    if (!Array.isArray(records)) return null;
    const length = records.length;
    if (!isCount(length) || length > ADMISSION_RECORDS_MAX) return null;
    const list: OwnerJob[] = [];
    for (let i = 0; i < length; i++) {
      const r: unknown = records[i];
      const job = at(r, 'job');
      const retryOf = at(r, 'retryOf');
      const attempt = at(r, 'attempt');
      const phase = at(r, 'phase');
      const cause = at(r, 'cause');
      if (
        !isPositiveId(job) ||
        (retryOf !== undefined && !isPositiveId(retryOf)) ||
        !isPositiveId(attempt) ||
        attempt > OWNER_ATTEMPTS_MAX ||
        typeof phase !== 'string' ||
        !(JOB_PHASES as readonly string[]).includes(phase) ||
        typeof cause !== 'string' ||
        !(END_CAUSES as readonly string[]).includes(cause)
      )
        return null;
      list.push(
        Object.freeze({
          job: namespace.peek('job', job),
          retryOf: retryOf === undefined ? undefined : namespace.peek('job', retryOf),
          attempt: namespace.peek('attempt', attempt),
          attemptNumber: attempt,
          phase,
          cause,
        })
      );
    }
    return { list: Object.freeze(list), full: length === ADMISSION_RECORDS_MAX };
  } catch {
    return null;
  }
}
