// The projection of production counters into checked diagnostic values
// (`openspec/changes/server-workbook-calculation/diagnostics.md`, "Account for each boundary",
// supervisor row; `../workbook-action-performance/diagnostics.md`, "Check the arithmetic of each
// completed report"; task 8.1). Test-side only. The gate composition calls it with the frozen
// snapshots of the supervisor boundaries and never feeds its result back into enforcement.
//
// A spec names the fixed keys of a snapshot: scalar counters, tables keyed by a code list, and
// lists of records with typed fields. The projection is strict:
// - An unknown field, an unknown table key, a value of the wrong type, or a list over its cap
//   refuses the whole projection. A refused projection carries no value, so nothing from an
//   unexpected object can leak.
// - A missing counter is `null` and a `missing-counter` problem. A counter at the largest safe
//   integer has saturated and is unavailable too. A rule that reads an unavailable value is
//   `unavailable`, never a pass.
// - Rules compare sums and constants with checked arithmetic, so an impossible total fails even
//   when each count stays below its limit.
// - Record rules count failing records. The projection exports tallies and counts only, never a
//   record or a job number.

import type { DecisionOutcome } from '../bench/action/schema.ts';
import {
  ADMISSION_EVENT_COUNTERS,
  ADMISSION_GAUGES,
  ADMISSION_JOB_FIELDS,
  ADMISSION_RECORDS_MAX,
  ADMISSION_REFUSALS,
  BUDGET_KEYS,
  CANCEL_REASONS,
  CLEANUP_CODES,
  END_CAUSES,
  EXIT_ATTRIBUTIONS,
  ISOLATION_JOB_FIELDS,
  ISOLATION_JOB_RING_SIZE,
  ISOLATION_REFUSALS,
  ISOLATION_SCALARS,
  JOB_PHASES,
  KILL_REASONS,
  LEDGER_KEYS,
  OPERATION_ENDS,
  QUEUE_KINDS,
  REAP_CODES,
  RESIDENCY_REASONS,
  RESIDENCY_SCALARS,
  RETIRE_CAUSES,
  RUN_STATES,
  SESSION_PHASES,
  SUPERVISOR_EVENT_COUNTERS,
  SUPERVISOR_REFUSALS,
  SUPERVISOR_SCALARS,
  WORK_TRUST,
  WORKER_PHASES,
} from './codes.ts';

/** A value that a rule reads. */
export type Operand =
  | { readonly scalar: string }
  | { readonly entry: readonly [table: string, key: string] }
  | { readonly total: string }
  | { readonly constant: number }
  | { readonly sum: readonly Operand[] };

export interface CounterRule {
  readonly id: string;
  readonly left: Operand;
  readonly op: 'le' | 'eq';
  readonly right: Operand;
}

/** The type of one record field. `optional` accepts `undefined` and reads it as null. */
export type FieldSpec =
  | { readonly kind: 'count'; readonly nullable?: boolean; readonly optional?: boolean }
  | { readonly kind: 'ms'; readonly nullable?: boolean; readonly optional?: boolean }
  /** Microseconds of a CPU charge that elapsed time can make fractional (see `CounterSpec`). */
  | { readonly kind: 'micros'; readonly nullable?: boolean; readonly optional?: boolean }
  | {
      readonly kind: 'code';
      readonly codes: readonly string[];
      readonly nullable?: boolean;
      readonly optional?: boolean;
    };

/**
 * A condition on one record. A null code is a known value: it is in no list. A null number is
 * unread, so a comparison with it is unavailable.
 */
export type Condition =
  | { readonly always: true }
  | { readonly all: readonly Condition[] }
  | { readonly field: string; readonly in: readonly string[] }
  | { readonly field: string; readonly op: 'gt' | 'ge' | 'eq'; readonly value: number }
  | { readonly field: string; readonly op: 'le-field' | 'lt-field'; readonly other: string }
  /** `field` equals `to - from`: one span on one clock, read from two times of the record. */
  | { readonly field: string; readonly op: 'eq-diff'; readonly from: string; readonly to: string }
  | { readonly field: string; readonly op: 'null' | 'not-null' };

export interface RecordRule {
  readonly id: string;
  readonly when: Condition;
  readonly require: Condition;
}

export interface ListSpec {
  readonly cap: number;
  readonly fields: Readonly<Record<string, FieldSpec>>;
  readonly rules: readonly RecordRule[];
}

export interface CounterSpec {
  readonly scalars: readonly string[];
  readonly tables: Readonly<Record<string, readonly string[]>>;
  /**
   * Tables whose owner keeps only the keys it counted (a partial record): an absent key is zero
   * by that owner's contract. Every other table needs every key.
   */
  readonly sparse?: readonly string[];
  /**
   * The counters that hold milliseconds, as `scalar` or `table.key`: a finite nonnegative number,
   * which a real clock makes fractional. Every other counter is a safe whole number.
   */
  readonly ms?: readonly string[];
  /**
   * The counters of CPU microseconds that admission can charge from elapsed time
   * (`admission/job-state.ts`, `settleJob`: `runMs * 1000` when the final CPU reading is missing):
   * a finite nonnegative number up to the largest safe integer, which a real clock makes
   * fractional. Only the counters named here accept a fraction.
   */
  readonly micros?: readonly string[];
  readonly lists: Readonly<Record<string, ListSpec>>;
  readonly rules: readonly CounterRule[];
}

export const PROJECTION_REFUSALS = [
  'not-object',
  'unknown-field',
  'invalid-value',
  'over-cap',
] as const;
export type ProjectionRefusal = (typeof PROJECTION_REFUSALS)[number];

export interface ProjectionProblem {
  readonly code: 'missing-counter' | 'saturated';
  /** The spec name of the counter: `scalar`, `table.key` or `list`. */
  readonly field: string;
}

export interface RuleResult {
  readonly id: string;
  readonly outcome: Extract<DecisionOutcome, 'pass' | 'fail' | 'unavailable'>;
  /** For a record rule: the records that failed. Zero for a counter rule. */
  readonly failures: number;
}

export interface ListProjection {
  readonly records: number;
  /** For each code field, the count of each code, and `null` for null or absent values. */
  readonly tallies: Readonly<Record<string, Readonly<Record<string, number>>>>;
}

export type Projection =
  | {
      readonly status: 'complete' | 'partial';
      readonly scalars: Readonly<Record<string, number | null>>;
      readonly tables: Readonly<Record<string, Readonly<Record<string, number | null>>>>;
      readonly lists: Readonly<Record<string, ListProjection | null>>;
      readonly rules: readonly RuleResult[];
      readonly problems: readonly ProjectionProblem[];
    }
  | { readonly status: 'refused'; readonly refusal: ProjectionRefusal };

const isCount = (v: unknown): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= 0;
const isMs = (v: unknown): v is number => typeof v === 'number' && Number.isFinite(v) && v >= 0;
const isMicros = (v: unknown): v is number => isMs(v) && v <= Number.MAX_SAFE_INTEGER;
const isPlain = (v: unknown): v is Record<string, unknown> =>
  v !== null &&
  typeof v === 'object' &&
  !Array.isArray(v) &&
  (Object.getPrototypeOf(v) === Object.prototype || Object.getPrototypeOf(v) === null);

class Refused {
  constructor(readonly reason: ProjectionRefusal) {}
}

/** The checked value of a field of one record, or a refusal. */
function fieldValue(spec: FieldSpec, value: unknown): number | string | null {
  if (value === undefined) {
    if (spec.optional === true) return null;
    throw new Refused('invalid-value');
  }
  if (value === null) {
    if (spec.nullable === true) return null;
    throw new Refused('invalid-value');
  }
  if (spec.kind === 'count' && isCount(value)) return value;
  if (spec.kind === 'ms' && isMs(value)) return value;
  if (spec.kind === 'micros' && isMicros(value)) return value;
  if (spec.kind === 'code' && typeof value === 'string' && spec.codes.includes(value)) return value;
  throw new Refused('invalid-value');
}

type Row = Readonly<Record<string, number | string | null>>;

/** `true`, `false` or `null` when the condition reads an unavailable value. */
function holds(c: Condition, row: Row): boolean | null {
  if ('always' in c) return true;
  if ('all' in c) {
    let known = true;
    for (const part of c.all) {
      const h = holds(part, row);
      if (h === false) return false;
      if (h === null) known = false;
    }
    return known ? true : null;
  }
  const v = row[c.field] ?? null;
  if ('in' in c) return v !== null && c.in.includes(String(v));
  if (c.op === 'null') return v === null;
  if (c.op === 'not-null') return v !== null;
  if (typeof v !== 'number') return null;
  if (c.op === 'le-field' || c.op === 'lt-field') {
    const o = row[c.other] ?? null;
    if (typeof o !== 'number') return null;
    return c.op === 'le-field' ? v <= o : v < o;
  }
  if (c.op === 'eq-diff') {
    const from = row[c.from] ?? null;
    const to = row[c.to] ?? null;
    if (typeof from !== 'number' || typeof to !== 'number') return null;
    return v === to - from;
  }
  if (c.op === 'gt') return v > c.value;
  if (c.op === 'ge') return v >= c.value;
  if (c.op === 'eq') return v === c.value;
  return null;
}

type Tables = Readonly<Record<string, Readonly<Record<string, number | null>>>>;

/** The value of an operand, or null when it reads an unavailable counter or overflows. */
function readOperand(
  o: Operand,
  scalars: Readonly<Record<string, number | null>>,
  tables: Tables
): number | null {
  if ('constant' in o) return o.constant;
  if ('scalar' in o) return scalars[o.scalar] ?? null;
  if ('entry' in o) return tables[o.entry[0]]?.[o.entry[1]] ?? null;
  const parts =
    'total' in o
      ? Object.values(tables[o.total] ?? { missing: null })
      : o.sum.map((p) => readOperand(p, scalars, tables));
  let total = 0;
  for (const p of parts) {
    if (p === null) return null;
    total += p;
    if (!Number.isSafeInteger(total)) return null;
  }
  return total;
}

/** The outcome of one counter rule. */
function ruleOutcome(
  r: CounterRule,
  scalars: Readonly<Record<string, number | null>>,
  tables: Tables
): RuleResult {
  const left = readOperand(r.left, scalars, tables);
  const right = readOperand(r.right, scalars, tables);
  const holds = left !== null && right !== null && (r.op === 'le' ? left <= right : left === right);
  const outcome = left === null || right === null ? 'unavailable' : holds ? 'pass' : 'fail';
  return { id: r.id, outcome, failures: 0 };
}

/** Projects a snapshot through a spec. Never throws on any input. */
export function projectCounters(spec: CounterSpec, snapshot: unknown): Projection {
  try {
    return project(spec, snapshot);
  } catch (e) {
    if (e instanceof Refused) return Object.freeze({ status: 'refused', refusal: e.reason });
    return Object.freeze({ status: 'refused', refusal: 'invalid-value' });
  }
}

function project(spec: CounterSpec, snapshot: unknown): Projection {
  if (!isPlain(snapshot)) throw new Refused('not-object');
  const known = new Set([...spec.scalars, ...Object.keys(spec.tables), ...Object.keys(spec.lists)]);
  for (const key of Object.keys(snapshot)) if (!known.has(key)) throw new Refused('unknown-field');
  const problems: ProjectionProblem[] = [];
  const unavailable = new Set<string>();
  const counter = (name: string, value: unknown): number | null => {
    if (value === undefined) {
      problems.push({ code: 'missing-counter', field: name });
      unavailable.add(name);
      return null;
    }
    const valid =
      spec.ms?.includes(name) === true
        ? isMs(value)
        : spec.micros?.includes(name) === true
          ? isMicros(value)
          : isCount(value);
    if (!valid || typeof value !== 'number') throw new Refused('invalid-value');
    if (value === Number.MAX_SAFE_INTEGER) {
      problems.push({ code: 'saturated', field: name });
      unavailable.add(name);
      return null;
    }
    return value;
  };

  const scalars: Record<string, number | null> = Object.create(null);
  for (const name of spec.scalars) scalars[name] = counter(name, snapshot[name]);
  const tables: Record<string, Record<string, number | null>> = Object.create(null);
  for (const [name, keys] of Object.entries(spec.tables)) {
    const raw = snapshot[name];
    const table: Record<string, number | null> = Object.create(null);
    if (raw === undefined) {
      for (const key of keys) table[key] = counter(`${name}.${key}`, undefined);
    } else {
      if (!isPlain(raw)) throw new Refused('invalid-value');
      for (const key of Object.keys(raw))
        if (!keys.includes(key)) throw new Refused('unknown-field');
      const sparse = spec.sparse?.includes(name) === true;
      for (const key of keys)
        table[key] = counter(`${name}.${key}`, sparse && raw[key] === undefined ? 0 : raw[key]);
    }
    tables[name] = Object.freeze(table);
  }

  const rules: RuleResult[] = [];
  const lists: Record<string, ListProjection | null> = Object.create(null);
  for (const [name, list] of Object.entries(spec.lists)) {
    const raw = snapshot[name];
    if (raw === undefined) {
      problems.push({ code: 'missing-counter', field: name });
      lists[name] = null;
      for (const r of list.rules) rules.push({ id: r.id, outcome: 'unavailable', failures: 0 });
      continue;
    }
    if (!Array.isArray(raw)) throw new Refused('invalid-value');
    if (raw.length > list.cap) throw new Refused('over-cap');
    const rows: Row[] = raw.map((record: unknown) => {
      if (!isPlain(record)) throw new Refused('invalid-value');
      for (const key of Object.keys(record))
        if (!(key in list.fields)) throw new Refused('unknown-field');
      const row: Record<string, number | string | null> = Object.create(null);
      for (const [field, fs] of Object.entries(list.fields))
        row[field] = fieldValue(fs, record[field]);
      return row;
    });
    const tallies: Record<string, Record<string, number>> = Object.create(null);
    for (const [field, fs] of Object.entries(list.fields)) {
      if (fs.kind !== 'code') continue;
      const tally: Record<string, number> = Object.create(null);
      for (const row of rows) {
        const key = row[field] === null ? 'null' : String(row[field]);
        tally[key] = (tally[key] ?? 0) + 1;
      }
      tallies[field] = Object.freeze(tally);
    }
    lists[name] = Object.freeze({ records: rows.length, tallies: Object.freeze(tallies) });
    for (const r of list.rules) {
      let failures = 0;
      let blind = false;
      for (const row of rows) {
        const when = holds(r.when, row);
        if (when === false) continue;
        const ok = when === null ? null : holds(r.require, row);
        if (ok === null) blind = true;
        else if (!ok) failures += 1;
      }
      rules.push({
        id: r.id,
        outcome: failures > 0 ? 'fail' : blind ? 'unavailable' : 'pass',
        failures,
      });
    }
  }

  for (const r of spec.rules) rules.push(ruleOutcome(r, scalars, tables));
  return Object.freeze({
    status: problems.length === 0 ? 'complete' : 'partial',
    scalars: Object.freeze(scalars),
    tables: Object.freeze(tables),
    lists: Object.freeze(lists),
    rules: Object.freeze(rules.map((r) => Object.freeze(r))),
    problems: Object.freeze(problems.map((p) => Object.freeze(p))),
  });
}

const scalar = (name: string): Operand => ({ scalar: name });
const entry = (table: string, key: string): Operand => ({ entry: [table, key] });
const le = (id: string, left: Operand, right: Operand): CounterRule => ({
  id,
  left,
  op: 'le',
  right,
});
const zero = (id: string, left: Operand): CounterRule => ({
  id,
  left,
  op: 'eq',
  right: { constant: 0 },
});

const positiveCount = (n: number, what: string): number => {
  if (!isCount(n) || n < 1) throw new TypeError(`${what} is not a positive count`);
  return n;
};

/** The fields of a record spec, in the order of the checked key list. */
const fieldsOf = <K extends string>(
  keys: readonly K[],
  types: Readonly<Record<K, FieldSpec>>
): Readonly<Record<string, FieldSpec>> =>
  Object.freeze(Object.fromEntries(keys.map((k) => [k, types[k]])));

/** The job records of the executor (`isolation/counters.ts`, `JobRecord`). */
export const ISOLATION_JOB_RECORD: ListSpec = Object.freeze({
  // The finished ring plus the active runs, at most one for each worker slot.
  cap: ISOLATION_JOB_RING_SIZE + 2,
  fields: fieldsOf(ISOLATION_JOB_FIELDS, {
    job: { kind: 'count' },
    attempt: { kind: 'count' },
    worker: { kind: 'count' },
    state: { kind: 'code', codes: RUN_STATES },
    phase: { kind: 'code', codes: WORKER_PHASES },
    refusal: { kind: 'code', codes: ISOLATION_REFUSALS, nullable: true },
    kill: { kind: 'code', codes: KILL_REASONS, nullable: true },
    attribution: { kind: 'code', codes: EXIT_ATTRIBUTIONS, nullable: true },
    cleanup: { kind: 'code', codes: CLEANUP_CODES },
    launchMs: { kind: 'ms', nullable: true },
    runMs: { kind: 'ms', nullable: true },
    cancelAckMs: { kind: 'ms', nullable: true },
    cpuMicros: { kind: 'count', nullable: true },
    memoryPeakBytes: { kind: 'count', nullable: true },
    oomKills: { kind: 'count', nullable: true },
    pidsPeak: { kind: 'count', nullable: true },
    pidsMaxEvents: { kind: 'count', nullable: true },
    cpuThrottled: { kind: 'count', nullable: true },
    result: { kind: 'count', nullable: true },
    stdoutBytes: { kind: 'count' },
    stderrBytes: { kind: 'count' },
  }),
  rules: Object.freeze([
    // A memory limit needs an external `oom_kill` reading (design.md, section 6).
    {
      id: 'isolation.memory-limit-proven',
      when: { field: 'attribution', in: ['memory-limit'] },
      require: { field: 'oomKills', op: 'gt', value: 0 },
    },
    // An exited run read its group usage. An `oom_kill` there is a memory limit.
    {
      id: 'isolation.oom-attributed',
      when: {
        all: [
          { field: 'attribution', op: 'not-null' },
          { field: 'oomKills', op: 'gt', value: 0 },
        ],
      },
      require: { field: 'attribution', in: ['memory-limit'] },
    },
    {
      id: 'isolation.attributed-after-exit',
      when: { field: 'attribution', op: 'not-null' },
      require: { field: 'state', in: ['exited', 'cleaned', 'quarantined'] },
    },
    {
      id: 'isolation.cleaned-verified',
      when: { field: 'state', in: ['cleaned'] },
      require: { field: 'cleanup', in: ['verified'] },
    },
    {
      id: 'isolation.completed-has-result',
      when: { field: 'attribution', in: ['completed'] },
      require: { field: 'result', op: 'not-null' },
    },
  ] satisfies RecordRule[]),
});

/** The executor counters (`isolation/counters.ts`, `CounterSnapshot`), for `maxWorkers` slots. */
export function isolationSpec(maxWorkers: number): CounterSpec {
  positiveCount(maxWorkers, 'maxWorkers');
  return Object.freeze({
    scalars: ISOLATION_SCALARS,
    tables: {
      refusals: ISOLATION_REFUSALS,
      exits: EXIT_ATTRIBUTIONS,
      kills: KILL_REASONS,
      cleanups: CLEANUP_CODES,
      reaps: REAP_CODES,
    },
    // The longest cancel acknowledgement, on the executor clock.
    ms: ['cancelAckMsMax'],
    lists: { jobs: ISOLATION_JOB_RECORD },
    rules: [
      le('isolation.releases-le-launches', scalar('releases'), scalar('launchRequests')),
      le('isolation.exits-le-releases', { total: 'exits' }, scalar('releases')),
      le('isolation.cleanups-le-launches', { total: 'cleanups' }, scalar('launchRequests')),
      le('isolation.kills-le-launches', { total: 'kills' }, scalar('launchRequests')),
      le('isolation.cancel-acks-le-requests', scalar('cancelAcks'), scalar('cancelRequests')),
      le('isolation.slots-le-peak', scalar('slotsInUse'), scalar('slotsPeak')),
      le('isolation.quarantined-le-slots', scalar('quarantinedSlots'), scalar('slotsInUse')),
      le('isolation.peak-le-workers', scalar('slotsPeak'), { constant: maxWorkers }),
    ],
  } satisfies CounterSpec);
}

/** The ended job records of admission (`admission/controller-types.ts`, `JobRecord`). */
export const ADMISSION_JOB_RECORD: ListSpec = Object.freeze({
  cap: ADMISSION_RECORDS_MAX,
  fields: fieldsOf(ADMISSION_JOB_FIELDS, {
    job: { kind: 'count' },
    retryOf: { kind: 'count', optional: true },
    queue: { kind: 'code', codes: QUEUE_KINDS },
    trust: { kind: 'code', codes: WORK_TRUST },
    attempt: { kind: 'count' },
    phase: { kind: 'code', codes: JOB_PHASES },
    cause: { kind: 'code', codes: END_CAUSES },
    cancelReason: { kind: 'code', codes: CANCEL_REASONS, optional: true },
    enqueuedAtMs: { kind: 'ms' },
    startedAtMs: { kind: 'ms', optional: true },
    endedAtMs: { kind: 'ms' },
    queueWaitMs: { kind: 'ms' },
    runMs: { kind: 'ms' },
    cpuAttemptMicros: { kind: 'count' },
    // The job CPU includes elapsed-time charges of earlier attempts, which can be fractional.
    cpuJobMicros: { kind: 'micros' },
    elapsedJobMs: { kind: 'ms' },
    contributors: { kind: 'count' },
  }),
  rules: Object.freeze([
    // A retry consumes the same job budget: the job CPU covers this attempt.
    {
      id: 'admission.attempt-within-job-cpu',
      when: { always: true },
      require: { field: 'cpuAttemptMicros', op: 'le-field', other: 'cpuJobMicros' },
    },
    {
      id: 'admission.ended-after-enqueued',
      when: { always: true },
      require: { field: 'enqueuedAtMs', op: 'le-field', other: 'endedAtMs' },
    },
    // Queue proof: the wait runs from queue entry to start, or to the end when the job never
    // started, on the admission clock (diagnostics.md: "record queue entry and exit on the same
    // clock"). The run runs from start to end.
    {
      id: 'admission.queue-wait-to-start',
      when: { field: 'startedAtMs', op: 'not-null' },
      require: { field: 'queueWaitMs', op: 'eq-diff', from: 'enqueuedAtMs', to: 'startedAtMs' },
    },
    {
      id: 'admission.queue-wait-to-end',
      when: { field: 'startedAtMs', op: 'null' },
      require: { field: 'queueWaitMs', op: 'eq-diff', from: 'enqueuedAtMs', to: 'endedAtMs' },
    },
    {
      id: 'admission.run-to-end',
      when: { field: 'startedAtMs', op: 'not-null' },
      require: { field: 'runMs', op: 'eq-diff', from: 'startedAtMs', to: 'endedAtMs' },
    },
    // Elapsed proof: a started job stays live on its final input until it ends (coalescing moves
    // only queued jobs), so the elapsed time charged to the input covers the run.
    {
      id: 'admission.elapsed-covers-run',
      when: { always: true },
      require: { field: 'runMs', op: 'le-field', other: 'elapsedJobMs' },
    },
    {
      id: 'admission.unstarted-has-no-run',
      when: { field: 'startedAtMs', op: 'null' },
      require: { field: 'runMs', op: 'eq', value: 0 },
    },
    {
      id: 'admission.has-contributor',
      when: { always: true },
      require: { field: 'contributors', op: 'ge', value: 1 },
    },
    // A retry links to an earlier job. Job ordinals only grow.
    {
      id: 'admission.retry-links-earlier',
      when: { field: 'retryOf', op: 'not-null' },
      require: { field: 'retryOf', op: 'lt-field', other: 'job' },
    },
  ] satisfies RecordRule[]),
});

/** The admission counters (`admission/counters.ts`, `AdmissionCounterSnapshot`) and records. */
export const ADMISSION_SPEC: CounterSpec = Object.freeze({
  scalars: [],
  tables: {
    events: ADMISSION_EVENT_COUNTERS,
    refusals: ADMISSION_REFUSALS,
    cancels: CANCEL_REASONS,
    ends: END_CAUSES,
    gauges: ADMISSION_GAUGES,
    peaks: ADMISSION_GAUGES,
  },
  // The sum of the queue waits, on the admission clock.
  ms: ['events.queueWaitMs'],
  // The discarded CPU includes the elapsed-time charge of an attempt without a final reading.
  micros: ['events.cpuDiscardedMicros'],
  lists: { jobs: ADMISSION_JOB_RECORD },
  rules: [
    // Each submission is admitted, coalesced, refused or a duplicate, which no counter counts.
    le(
      'admission.outcomes-le-submitted',
      { sum: [entry('events', 'admitted'), entry('events', 'coalesced'), { total: 'refusals' }] },
      entry('events', 'submitted')
    ),
    le('admission.ends-le-admitted', { total: 'ends' }, entry('events', 'admitted')),
    le(
      'admission.dispatched-le-admitted',
      { sum: [entry('events', 'dispatchedCalculation'), entry('events', 'dispatchedEdit')] },
      entry('events', 'admitted')
    ),
    le('admission.retries-le-admitted', entry('events', 'retries'), entry('events', 'admitted')),
    // Every cancel request names its reason. A queued or late cancel adds a reason only.
    le('admission.cancel-requests-le-reasons', entry('events', 'cancelRequested'), {
      total: 'cancels',
    }),
    ...ADMISSION_GAUGES.map((g) =>
      le(`admission.gauge-le-peak.${g}`, entry('gauges', g), entry('peaks', g))
    ),
  ],
} satisfies CounterSpec);

/** The supervisor telemetry (`supervisor/telemetry.ts`, `SupervisorCounterSnapshot`). */
export function supervisorSpec(maxWorkers: number): CounterSpec {
  positiveCount(maxWorkers, 'maxWorkers');
  const event = (k: string): Operand => entry('events', k);
  return Object.freeze({
    scalars: SUPERVISOR_SCALARS,
    tables: {
      events: SUPERVISOR_EVENT_COUNTERS,
      refusals: SUPERVISOR_REFUSALS,
      operationEnds: OPERATION_ENDS,
      retires: RETIRE_CAUSES,
    },
    lists: {},
    rules: [
      le('supervisor.residents-le-peak', scalar('residents'), scalar('peakResidents')),
      le('supervisor.peak-le-workers', scalar('peakResidents'), { constant: maxWorkers }),
      le(
        'supervisor.outcomes-le-submitted',
        { sum: [event('accepted'), event('coalesced'), event('duplicates')] },
        event('submitted')
      ),
      le('supervisor.jobs-ended-le-accepted', event('jobsEnded'), event('accepted')),
      le('supervisor.preemptions-le-starts', event('preemptions'), event('starts')),
      le('supervisor.waited-le-starts', event('startsWaited'), event('starts')),
      // A refused begin is counted when the job's operation ends, after its start.
      le('supervisor.begin-refused-le-starts', event('beginRefused'), event('starts')),
      // Loss visibility: an observer that threw lost a diagnostic event.
      zero('supervisor.observer-delivered', event('observerFailures')),
    ],
  } satisfies CounterSpec);
}

/** The residency counters (`residency/manager-types.ts`, `ResidencyCounters`). */
export function residencySpec(maxWorkers: number): CounterSpec {
  positiveCount(maxWorkers, 'maxWorkers');
  return Object.freeze({
    scalars: RESIDENCY_SCALARS,
    tables: { sessions: SESSION_PHASES, refusals: RESIDENCY_REASONS, storage: LEDGER_KEYS },
    sparse: ['refusals'],
    lists: {},
    rules: [
      le('residency.resident-le-peak', scalar('residentWorkers'), scalar('peakResidentWorkers')),
      le('residency.peak-le-workers', scalar('peakResidentWorkers'), { constant: maxWorkers }),
      // Each started eviction ends once, as completed or failed.
      le(
        'residency.evictions-settled-le-started',
        { sum: [scalar('evictionsCompleted'), scalar('evictionsFailed')] },
        scalar('evictionsStarted')
      ),
      le('residency.saves-released-le-granted', scalar('savesReleased'), scalar('savesGranted')),
      le(
        'residency.storage-le-peak',
        entry('storage', 'chargedBytes'),
        entry('storage', 'peakChargedBytes')
      ),
      // Loss visibility: a residency event sink that threw lost a diagnostic event.
      zero('residency.diagnostics-delivered', scalar('diagnosticFailures')),
    ],
  } satisfies CounterSpec);
}

/** The transport in-flight budget (`transport/budget.ts`, `BudgetCounters`). */
export const TRANSPORT_SPEC: CounterSpec = Object.freeze({
  scalars: BUDGET_KEYS,
  tables: {},
  lists: {},
  rules: [
    le('transport.reserved-le-peak', scalar('reservedBytes'), scalar('peakReservedBytes')),
    le('transport.peak-le-limit', scalar('peakReservedBytes'), scalar('limitBytes')),
    le('transport.charged-le-reserved', scalar('chargedBytes'), scalar('reservedBytes')),
    le('transport.charged-le-peak', scalar('chargedBytes'), scalar('peakChargedBytes')),
    le('transport.releases-le-reservations', scalar('releases'), scalar('reservations')),
  ],
} satisfies CounterSpec);

/**
 * The rules across owners of one `WorkbookSupervisor.counters()` snapshot. Each one follows a
 * single effect path: admission counts before the supervisor acts on the effect.
 */
export const CROSS_RULES: readonly CounterRule[] = Object.freeze([
  le('cross.starts-le-dispatched', entry('supervisor.events', 'starts'), {
    sum: [
      entry('admission.events', 'dispatchedCalculation'),
      entry('admission.events', 'dispatchedEdit'),
    ],
  }),
  le('cross.jobs-ended-le-ends', entry('supervisor.events', 'jobsEnded'), {
    total: 'admission.ends',
  }),
  // A cancel effect exists only after admission counted the request.
  le(
    'cross.cancels-sent-le-requested',
    entry('supervisor.events', 'cancelsSent'),
    entry('admission.events', 'cancelRequested')
  ),
  le(
    'cross.terminates-le-requested',
    entry('supervisor.events', 'terminates'),
    entry('admission.events', 'terminateRequested')
  ),
]);

/** Projects an executor snapshot. Call with the frozen result of the executor counters. */
export const projectIsolation = (snapshot: unknown, options: { maxWorkers: number }): Projection =>
  projectCounters(isolationSpec(options.maxWorkers), snapshot);

/** Projects the admission counters and its ended job records. */
export function projectAdmission(counters: unknown, records: unknown): Projection {
  try {
    if (!isPlain(counters)) return Object.freeze({ status: 'refused', refusal: 'not-object' });
    if ('jobs' in counters) return Object.freeze({ status: 'refused', refusal: 'unknown-field' });
    return projectCounters(ADMISSION_SPEC, { ...counters, jobs: records });
  } catch {
    // A hostile owner object refuses, never throws.
    return Object.freeze({ status: 'refused', refusal: 'invalid-value' });
  }
}

/** The owners of one supervisor snapshot. */
export const SUPERVISOR_PARTS = ['supervisor', 'admission', 'residency', 'transport'] as const;
export type SupervisorPart = (typeof SUPERVISOR_PARTS)[number];

export type SupervisorProjection =
  | {
      readonly status: 'complete' | 'partial';
      readonly parts: Readonly<Record<SupervisorPart, Projection>>;
      readonly cross: readonly RuleResult[];
    }
  | { readonly status: 'refused'; readonly refusal: ProjectionRefusal };

/** The specs of the owners of one supervisor snapshot. */
export const supervisorSpecs = (
  maxWorkers: number
): Readonly<Record<SupervisorPart, CounterSpec>> =>
  Object.freeze({
    supervisor: supervisorSpec(maxWorkers),
    admission: ADMISSION_SPEC,
    residency: residencySpec(maxWorkers),
    transport: TRANSPORT_SPEC,
  });

/**
 * Projects `WorkbookSupervisor.counters()` and `records()`: each owner through its spec, then
 * the cross-owner rules. An owner that refuses makes the whole projection refused.
 */
export function projectSupervisor(
  counters: unknown,
  records: unknown,
  options: { maxWorkers: number }
): SupervisorProjection {
  // Never throws on any input: a hostile owner object refuses the whole projection.
  const specs = supervisorSpecs(options.maxWorkers);
  try {
    return projectParts(specs, counters, records);
  } catch {
    return Object.freeze({ status: 'refused', refusal: 'invalid-value' });
  }
}

function projectParts(
  specs: Readonly<Record<SupervisorPart, CounterSpec>>,
  counters: unknown,
  records: unknown
): SupervisorProjection {
  if (!isPlain(counters)) return Object.freeze({ status: 'refused', refusal: 'not-object' });
  for (const key of Object.keys(counters))
    if (!(SUPERVISOR_PARTS as readonly string[]).includes(key))
      return Object.freeze({ status: 'refused', refusal: 'unknown-field' });
  const parts = Object.create(null) as Record<SupervisorPart, Projection>;
  for (const part of SUPERVISOR_PARTS) {
    let raw: unknown;
    try {
      raw = counters[part];
    } catch {
      return Object.freeze({ status: 'refused', refusal: 'invalid-value' });
    }
    // A missing owner projects as all counters missing: partial, never refused, never zero.
    const present = raw === undefined ? {} : raw;
    const projected =
      part === 'admission'
        ? projectAdmission(present, records)
        : projectCounters(specs[part], present);
    if (projected.status === 'refused') return projected;
    parts[part] = projected;
  }
  const scalars: Record<string, number | null> = Object.create(null);
  const tables: Record<string, Readonly<Record<string, number | null>>> = Object.create(null);
  for (const part of SUPERVISOR_PARTS) {
    const p = parts[part];
    if (p.status === 'refused') continue;
    for (const [k, v] of Object.entries(p.scalars)) scalars[`${part}.${k}`] = v;
    for (const [k, v] of Object.entries(p.tables)) tables[`${part}.${k}`] = v;
  }
  const cross = CROSS_RULES.map((r) => Object.freeze(ruleOutcome(r, scalars, tables)));
  const complete = SUPERVISOR_PARTS.every((part) => parts[part].status === 'complete');
  return Object.freeze({
    status: complete ? 'complete' : 'partial',
    parts: Object.freeze(parts),
    cross: Object.freeze(cross),
  });
}
