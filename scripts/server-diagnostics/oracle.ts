// A tiny synthetic oracle for worker boundary traces
// (`openspec/changes/server-workbook-calculation/diagnostics.md`, "Explain invalidation and
// memory": "Verify each set against an independent synthetic oracle. Counts alone can hide a
// wrong dependency"). Test-side only.
//
// A scenario lists a few jobs and the fate of each attempt. `expectScenario` derives the expected
// answer from the scenario alone, with plain arithmetic, without reading a trace. `driveScenario`
// is a double of the supervisor, admission, isolation and worker boundaries: it writes the records
// that those boundaries would write for the scenario. `compareToOracle` compares a reconciliation
// with the expectation as sets of jobs, so two swapped jobs fail even when every count matches.
//
// Identities in a scenario are raw positive integers. Only the trusted harness maps them, through
// the namespace `peek`, to compare. No raw identity reaches a result.

import { DIAGNOSTIC_LIMITS, type Clock } from './catalog.ts';
import { JOB_PHASES } from './codes.ts';
import type { RunNamespace } from './namespace.ts';
import type { Recorder } from './recorder.ts';
import type { Reconciliation } from './reconcile.ts';

/** How one attempt ends. `expired` never starts. */
export const ATTEMPT_FATES = [
  'completed',
  'failed',
  'cancelled',
  'lost',
  'memory-limit',
  'expired',
] as const;
export type AttemptFate = (typeof ATTEMPT_FATES)[number];

export interface ScenarioAttempt {
  readonly id: number;
  readonly worker: number;
  readonly fate: AttemptFate;
  /** The CPU of the attempt, read from outside the worker. Zero for `expired`. */
  readonly cpuMicros: number;
  /** The admission phases that the worker confirmed, as a count from the start of the list. */
  readonly phases: number;
  /** For `memory-limit`: whether isolation read a memory limit event. */
  readonly proven?: boolean;
}

export interface ScenarioJob {
  readonly id: number;
  readonly attempts: readonly ScenarioAttempt[];
  /** The raw identity of a later job of the scenario that replaces this one. */
  readonly supersededBy?: number;
}

export interface Scenario {
  readonly jobs: readonly ScenarioJob[];
  /** The first raw handoff identity. Each handoff takes the next one. */
  readonly handoffBase: number;
}

/** The expected answer, keyed by raw identity. */
export interface Expectation {
  readonly ends: ReadonlyMap<number, string>;
  readonly exits: ReadonlyMap<number, string | null>;
  readonly lastPhase: ReadonlyMap<number, string | null>;
  readonly supersededBy: ReadonlyMap<number, number | null>;
  readonly cpuUsefulMicros: number;
  readonly cpuDiscardedMicros: number;
}

/** The end cause that admission records for a fate. An unproven limit is a lost worker. */
const endOf = (a: ScenarioAttempt, superseded: boolean): string => {
  if (superseded) return 'cancelled';
  if (a.fate === 'memory-limit') return a.proven === true ? 'memory-limit' : 'lost';
  return a.fate;
};

/** The exit that external evidence proves for a fate. */
const exitOf = (a: ScenarioAttempt, superseded: boolean): string | null => {
  if (a.fate === 'expired') return null;
  if (superseded) return 'cancelled';
  if (a.fate === 'lost') return 'worker-lost';
  if (a.fate === 'memory-limit') return a.proven === true ? 'memory-limit' : 'worker-lost';
  return a.fate;
};

/** The expected answer, from the scenario alone. */
export function expectScenario(scenario: Scenario): Expectation {
  const ends = new Map<number, string>();
  const exits = new Map<number, string | null>();
  const lastPhase = new Map<number, string | null>();
  const supersededBy = new Map<number, number | null>();
  let useful = 0;
  let discarded = 0;
  for (const job of scenario.jobs) {
    const superseded = job.supersededBy !== undefined;
    const last = job.attempts[job.attempts.length - 1]!;
    ends.set(job.id, endOf(last, superseded));
    const started = job.attempts.filter((a) => a.fate !== 'expired');
    const lastStarted = started[started.length - 1];
    exits.set(
      job.id,
      lastStarted === undefined ? null : exitOf(lastStarted, superseded && lastStarted === last)
    );
    lastPhase.set(
      job.id,
      lastStarted === undefined || lastStarted.phases === 0
        ? null
        : JOB_PHASES[lastStarted.phases - 1]!
    );
    supersededBy.set(job.id, job.supersededBy ?? null);
    for (const a of job.attempts) {
      if (a === last && a.fate === 'completed' && !superseded) useful += a.cpuMicros;
      else discarded += a.cpuMicros;
    }
  }
  return {
    ends,
    exits,
    lastPhase,
    supersededBy,
    cpuUsefulMicros: useful,
    cpuDiscardedMicros: discarded,
  };
}

/** Manual monotonic clocks, one for each process, advanced by the driver. */
export interface ManualClocks {
  readonly clocks: Readonly<Record<Clock, () => number>>;
  advance(clock: Clock, ms: number): void;
}

export function manualClocks(): ManualClocks {
  const now: Record<Clock, number> = { supervisor: 0, worker: 0, client: 0, harness: 0 };
  return {
    clocks: {
      supervisor: () => now.supervisor,
      worker: () => now.worker,
      client: () => now.client,
      harness: () => now.harness,
    },
    advance(clock, ms) {
      now[clock] += ms;
    },
  };
}

/**
 * Writes the records of the scenario, as the boundaries would. Returns the sequence numbers of
 * the worker records, so a test can remove one to simulate its loss.
 */
export function driveScenario(
  scenario: Scenario,
  recorder: Recorder,
  clocks: ManualClocks
): { readonly workerSeqs: readonly number[]; readonly handoffSeqs: readonly number[] } {
  let handoff = scenario.handoffBase;
  const workerSeqs: number[] = [];
  const handoffSeqs: number[] = [];
  const rec = (input: Parameters<Recorder['record']>[0]): number | null => {
    clocks.advance(input.author === 'worker' ? 'worker' : 'supervisor', 1);
    const r = recorder.record(input);
    const seq = r.seq;
    if (seq !== null && input.author === 'worker') workerSeqs.push(seq);
    if (seq !== null && (input.kind === 'send' || input.kind === 'receive')) handoffSeqs.push(seq);
    return r.ok ? r.seq : null;
  };
  for (const job of scenario.jobs) {
    const superseded = job.supersededBy !== undefined;
    let jobCpu = 0;
    let previousEnd: number | null = null;
    job.attempts.forEach((a, i) => {
      const base = { job: job.id, attempt: a.id };
      if (i === 0) rec({ author: 'admission', kind: 'admit', ...base });
      else
        rec({
          author: 'admission',
          kind: 'retry',
          ...base,
          causes: previousEnd === null ? [] : [previousEnd],
        });
      rec({ author: 'admission', kind: 'queue-enter', ...base });
      const last = i === job.attempts.length - 1;
      if (a.fate === 'expired') {
        previousEnd = rec({
          author: 'admission',
          kind: 'end',
          code: 'expired',
          ...base,
          value: jobCpu,
        });
        return;
      }
      rec({ author: 'admission', kind: 'queue-exit', ...base });
      const start = rec({ author: 'isolation', kind: 'start', ...base, worker: a.worker });
      const release = handoff++;
      const sent = rec({
        author: 'supervisor',
        kind: 'send',
        handoff: release,
        worker: a.worker,
        value: 64,
        causes: start === null ? [] : [start],
      });
      rec({
        author: 'worker',
        kind: 'receive',
        handoff: release,
        worker: a.worker,
        value: 64,
        causes: sent === null ? [] : [sent],
      });
      for (let p = 0; p < a.phases; p += 1) {
        const claim = rec({ author: 'worker', kind: 'phase', code: JOB_PHASES[p]!, ...base });
        rec({
          author: 'supervisor',
          kind: 'phase',
          code: JOB_PHASES[p]!,
          ...base,
          causes: claim === null ? [] : [claim],
        });
      }
      // Two external readings: half, then the total.
      rec({ author: 'isolation', kind: 'cpu', ...base, value: Math.floor(a.cpuMicros / 2) });
      rec({ author: 'isolation', kind: 'cpu', ...base, value: a.cpuMicros });
      jobCpu += a.cpuMicros;
      const stoppedBySupersession = superseded && last;
      if (a.fate === 'cancelled' || stoppedBySupersession) {
        const request = rec({
          author: 'admission',
          kind: 'cancel-request',
          code: stoppedBySupersession ? 'superseded' : 'client',
          ...base,
        });
        rec({
          author: 'worker',
          kind: 'cancel-ack',
          ...base,
          causes: request === null ? [] : [request],
        });
      }
      if (
        a.fate === 'completed' ||
        a.fate === 'failed' ||
        a.fate === 'cancelled' ||
        stoppedBySupersession
      ) {
        const result = handoff++;
        const out = rec({
          author: 'worker',
          kind: 'send',
          handoff: result,
          worker: a.worker,
          value: 32,
        });
        rec({
          author: 'supervisor',
          kind: 'receive',
          handoff: result,
          worker: a.worker,
          value: 32,
          causes: out === null ? [] : [out],
        });
      } else {
        // The worker stops before its last record arrives: a send with no receive.
        rec({ author: 'worker', kind: 'send', handoff: handoff++, worker: a.worker, value: 32 });
      }
      if (a.fate === 'memory-limit' && a.proven === true)
        rec({ author: 'isolation', kind: 'limit-event', code: 'memory', worker: a.worker });
      rec({
        author: 'isolation',
        kind: 'exit',
        code: exitOf(a, stoppedBySupersession),
        worker: a.worker,
      });
      rec({ author: 'isolation', kind: 'cleanup', code: 'verified', worker: a.worker });
      previousEnd = rec({
        author: 'admission',
        kind: 'end',
        code: endOf(a, stoppedBySupersession),
        ...base,
        value: jobCpu,
      });
    });
    if (superseded)
      rec({ author: 'admission', kind: 'supersede', job: job.id, related: job.supersededBy });
  }
  return { workerSeqs, handoffSeqs };
}

/** One disagreement between a reconciliation and the oracle. */
export interface OracleMismatch {
  readonly check:
    'job-set' | 'end' | 'exit' | 'last-phase' | 'superseded-by' | 'useful-cpu' | 'discarded-cpu';
  /** The run-local ordinal of the job, or null for a total. */
  readonly job: number | null;
}

/** Compares a reconciliation with the oracle. Empty when they agree on every set and total. */
export function compareToOracle(
  expected: Expectation,
  actual: Reconciliation,
  namespace: RunNamespace
): readonly OracleMismatch[] {
  const out: OracleMismatch[] = [];
  const push = (m: OracleMismatch): void => {
    if (out.length < DIAGNOSTIC_LIMITS.findings) out.push(m);
  };
  const byOrdinal = new Map(actual.jobs.map((j) => [j.job, j]));
  const expectedOrdinals = new Set<number>();
  for (const [raw, end] of expected.ends) {
    const ordinal = namespace.peek('job', raw);
    const job = ordinal === null ? undefined : byOrdinal.get(ordinal);
    if (ordinal === null || job === undefined) {
      push({ check: 'job-set', job: ordinal });
      continue;
    }
    expectedOrdinals.add(ordinal);
    if (job.end !== end) push({ check: 'end', job: ordinal });
    if (job.provenExit !== expected.exits.get(raw)) push({ check: 'exit', job: ordinal });
    if (job.lastPhase !== expected.lastPhase.get(raw)) push({ check: 'last-phase', job: ordinal });
    const replacement = expected.supersededBy.get(raw) ?? null;
    if (job.supersededBy !== (replacement === null ? null : namespace.peek('job', replacement)))
      push({ check: 'superseded-by', job: ordinal });
  }
  for (const j of actual.jobs)
    if (!expectedOrdinals.has(j.job)) push({ check: 'job-set', job: j.job });
  if (actual.totals.cpuUsefulMicros !== expected.cpuUsefulMicros)
    push({ check: 'useful-cpu', job: null });
  if (actual.totals.cpuDiscardedMicros !== expected.cpuDiscardedMicros)
    push({ check: 'discarded-cpu', job: null });
  return out;
}
