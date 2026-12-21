// The evidence and verdict of the workbook open and read study (server-workbook-calculation task
// 2.2; design section 6 for the worker group; validation.md, "Checks to add before release").
// Development-only. ECMA-376 is silent on server resources.
//
// One record per case, in catalog order. A record holds: the executor preflight; the outside
// readings at the planned steps; the exercise result (fixed step codes, exact counts, its own
// verdict); a fixed fault code when the case did not finish; the event summary; the supervisor
// close report; the launch count; and the cleanup. Every record is read strictly first
// (`evidence-shape.ts`). The check then compares each value with the workload of the case
// (`cases.ts`, `telemetry.ts`): exact counts, exact steps and outcomes, complete and consistent
// readings, exact launches, an exact event summary and a clean close. The study accepts only with
// every case of the catalog and zero gaps. The saved verdicts must equal a recomputation. A gap
// without a case fails every result row. A gap field is a fixed code, never text from the file.
import { PIN_FORMATS, type StudyPins } from '../server-isolation/study-envelope';
import { own, rec } from '../server-limits/json';
import { canonicalJson } from '../server-limits/profile';
import {
  CASE_IDS,
  CASE_STEPS,
  COUNT_KEYS,
  OUTCOME_CODES,
  SAMPLE_PLAN,
  type WorkbookCaseId,
  expectedCounts,
  expectedLaunches,
  isWorkbookCaseId,
} from './cases';
import { CLOSE_KEYS, readCaseRecord } from './evidence-shape';
import type { ExerciseResult } from './exercise-types';
import type { OutsideSample } from './observations';
import { PROFILE_ID, WORKBOOK_PROFILE, profileSha256 } from './profile';
import type { Activation } from './activations';
import { activationGaps } from './evidence-opens';
import { type Telemetry, telemetryMismatches } from './telemetry';

export const EVIDENCE_SCHEMA = 'server-calculation-evidence/5';

/** `executor.open()` of a case: the controllers it found and its reap of the namespace. */
export interface CasePreflight {
  readonly controllers: readonly string[];
  readonly reaped: string;
}

export interface WorkbookCaseRecord {
  readonly case: WorkbookCaseId;
  readonly preflight: CasePreflight | null;
  readonly samples: readonly OutsideSample[];
  /** Null when the case did not finish: see `fault`. */
  readonly exercise: ExerciseResult | null;
  /** A fixed code when the case did not finish, else null. */
  readonly fault: string | null;
  /** Events that the case could not keep past `maxEvents`. */
  readonly eventsDropped: number;
  /** The summary of the kept events (`summarizeTelemetry`). */
  readonly telemetry: Telemetry;
  /** The worker opens of the case, paired from the kept events (`summarizeActivations`). */
  readonly activations: readonly Activation[];
  /** Open events that did not pair exactly or broke the contract. */
  readonly activationFaults: number;
  readonly supervisorClose: Readonly<Record<string, number>> | null;
  /** Launch requests of the executor in the case. */
  readonly launches: number | null;
  /** `executor.close()` of the case. */
  readonly reap: string;
  /** Worker groups left after the close, read from outside. */
  readonly workerGroupsLeft: number | null;
  readonly storeRemoved: boolean;
}

export type GapCode =
  | 'schema-mismatch'
  | 'profile-mismatch'
  | 'pins-mismatch'
  | 'case-unknown'
  | 'case-order'
  | 'case-missing'
  | 'record-invalid'
  | 'preflight-failed'
  | 'case-fault'
  | 'exercise-missing'
  | 'steps-mismatch'
  | 'outcome-failed'
  | 'counts-invalid'
  | 'counts-mismatch'
  | 'exercise-failed'
  | 'events-dropped'
  | 'sample-steps'
  | 'sample-invalid'
  | 'sample-unread'
  | 'sample-inconsistent'
  | 'limits-mismatch'
  | 'memory-exceeded'
  | 'cpu-exceeded'
  | 'activation-unpaired'
  | 'activation-modes'
  | 'open-work-mismatch'
  | 'open-unread'
  | 'open-inconsistent'
  | 'views-mismatch'
  | 'oom-kill'
  | 'launches-mismatch'
  | 'telemetry-mismatch'
  | 'supervisor-unclean'
  | 'cleanup-failed'
  | 'verdict-mismatch';

export interface Gap {
  readonly code: GapCode;
  readonly case?: WorkbookCaseId;
  readonly field?: string;
}

export interface WorkbookCheck {
  readonly accepted: boolean;
  readonly gaps: readonly Gap[];
}

/** The fault codes of `runCase`. Any other fault text is reported as `unknown`. */
export const FAULT_CODES = [
  'activation',
  'prepare',
  'compose',
  'exercise-threw',
  'deadline',
  'not-composed',
  'harness',
  'close',
  'reap',
  'cleanup-late',
] as const;

/** The controllers that every case needs, exactly. */
const CONTROLLERS = ['cpu', 'memory', 'pids'] as const;

/** True when the supervisor close kept nothing: every field of the report is 0. */
export function supervisorClean(close: Readonly<Record<string, unknown>> | null): boolean {
  return close !== null && CLOSE_KEYS.every((k) => close[k] === 0);
}

/** True when a case left nothing behind, so the namespace may serve the next case. */
export function caseReusable(r: WorkbookCaseRecord): boolean {
  return (
    r.reap === 'clean' &&
    r.storeRemoved &&
    r.workerGroupsLeft === 0 &&
    supervisorClean(r.supervisorClose)
  );
}

export type GapSink = (code: GapCode, field?: string) => void;

/** Steps in order with known outcomes; exact counts; the exercise verdict. */
function exerciseGaps(id: WorkbookCaseId, x: ExerciseResult, gap: GapSink) {
  const want = CASE_STEPS[id];
  if (
    x.case !== id ||
    x.steps.length !== want.length ||
    x.steps.some(
      (s, i) => s.step !== want[i] || !(OUTCOME_CODES as readonly string[]).includes(s.outcome)
    )
  )
    gap('steps-mismatch');
  x.steps.forEach((s, i) => {
    if (s.outcome === 'failed' && s.step === want[i]) gap('outcome-failed', want[i]);
  });
  const keys = Object.keys(x.counts);
  if (keys.length !== COUNT_KEYS.length || !COUNT_KEYS.every((k) => keys.includes(k)))
    gap('counts-invalid');
  const counts = expectedCounts(id);
  for (const k of COUNT_KEYS) {
    const v = own(x.counts, k);
    const w = counts[k];
    if (v !== w) gap('counts-mismatch', k);
  }
  if (x.pass !== true) gap('exercise-failed');
}

/** The planned readings, each complete, within the limits and consistent with the last one. */
function sampleGaps(id: WorkbookCaseId, samples: readonly OutsideSample[], gap: GapSink) {
  const plan = SAMPLE_PLAN[id];
  if (samples.length !== plan.length || samples.some((s, i) => s.step !== plan[i]![0]))
    gap('sample-steps');
  const w = WORKBOOK_PROFILE.worker;
  const deadlineMicros = WORKBOOK_PROFILE.caseDeadlineMs * 1000;
  let groupNumber = 1;
  samples.forEach((s, i) => {
    const planned = plan[i];
    if (planned?.[1]) groupNumber++;
    // A field names the planned step, or only the index: never a step text from the file.
    const field = planned !== undefined && s.step === planned[0] ? `${i}:${planned[0]}` : String(i);
    const prev = i > 0 ? samples[i - 1]! : null;
    if (
      s.tMicros <= 0 ||
      s.tMicros > deadlineMicros ||
      (prev !== null && s.tMicros <= prev.tMicros)
    )
      gap('sample-invalid', field);
    const l = s.limits;
    const values = [
      s.workerGroups,
      s.groupNumber,
      s.memoryCurrentBytes,
      s.memoryPeakBytes,
      s.oomKill,
      s.cpuUsageMicros,
      s.pidsCurrent,
      s.workOomKills,
    ];
    if (values.some((v) => v === null) || l === null) {
      gap('sample-unread', field);
      return;
    }
    if (
      l.memoryMaxBytes !== w.memoryMaxBytes ||
      l.swapMaxBytes !== w.swapMaxBytes ||
      l.cpuQuotaMicros !== w.cpuQuotaMicros ||
      l.cpuPeriodMicros !== w.cpuPeriodMicros ||
      l.pidsMax !== w.pidsMax
    )
      gap('limits-mismatch', field);
    const current = s.memoryCurrentBytes!;
    const peak = s.memoryPeakBytes!;
    const cpu = s.cpuUsageMicros!;
    const pids = s.pidsCurrent!;
    // The same worker group: its peak and CPU counters never decrease. A new worker starts again.
    const same = prev !== null && planned !== undefined && !planned[1];
    if (
      s.workerGroups !== 1 ||
      s.groupNumber !== groupNumber ||
      current <= 0 ||
      peak < current ||
      cpu <= 0 ||
      pids < 1 ||
      pids > w.pidsMax ||
      (same &&
        (prev.memoryPeakBytes === null ||
          prev.cpuUsageMicros === null ||
          peak < prev.memoryPeakBytes ||
          cpu < prev.cpuUsageMicros))
    )
      gap('sample-inconsistent', field);
    if (peak > w.memoryMaxBytes) gap('memory-exceeded', field);
    // A worker group runs at most `pidsMax` tasks, each on at most one CPU, so its CPU time can
    // never exceed the wall time times `pidsMax`, plus one period for rounding. A worker starts
    // no earlier than its case, and a new worker after the planned loss starts its count again.
    const cpuBound = (micros: number) => micros * w.pidsMax + w.cpuPeriodMicros;
    if (
      cpu > cpuBound(s.tMicros) ||
      (prev !== null &&
        prev.cpuUsageMicros !== null &&
        cpu - (same ? prev.cpuUsageMicros : 0) > cpuBound(s.tMicros - prev.tMicros))
    )
      gap('cpu-exceeded', field);
    // The work group counts every worker of the case, removed ones too: no kill by memory.
    if (s.oomKill !== 0 || s.workOomKills !== 0) gap('oom-kill', field);
  });
}

/** Check one strictly read record against the workload of its case. */
export function checkCase(r: WorkbookCaseRecord): Gap[] {
  const gaps: Gap[] = [];
  const id = r.case;
  const gap: GapSink = (code, field) =>
    gaps.push(field === undefined ? { code, case: id } : { code, case: id, field });
  const pre = r.preflight;
  if (
    pre === null ||
    pre.reaped !== 'clean' ||
    pre.controllers.length !== CONTROLLERS.length ||
    !CONTROLLERS.every((c) => pre.controllers.includes(c))
  )
    gap('preflight-failed');
  if (r.fault !== null)
    gap('case-fault', (FAULT_CODES as readonly string[]).includes(r.fault) ? r.fault : 'unknown');
  if (r.exercise === null) gap('exercise-missing');
  else exerciseGaps(id, r.exercise, gap);
  if (r.eventsDropped !== 0) gap('events-dropped');
  sampleGaps(id, r.samples, gap);
  if (r.launches !== expectedLaunches(id)) gap('launches-mismatch');
  for (const k of telemetryMismatches(id, r.telemetry)) gap('telemetry-mismatch', k);
  // Every worker that the executor launched became ready under the supervisor.
  if (r.launches !== r.telemetry.workersReady) gap('telemetry-mismatch', 'launches');
  activationGaps(id, r, gap);
  if (!supervisorClean(r.supervisorClose)) gap('supervisor-unclean');
  if (r.reap !== 'clean' || r.workerGroupsLeft !== 0 || !r.storeRemoved) gap('cleanup-failed');
  return gaps;
}

/** Exactly the six pins of a study, each in its format. */
export function pinsComplete(pins: unknown): pins is StudyPins {
  const r = rec(pins);
  const names = Object.keys(PIN_FORMATS) as (keyof StudyPins)[];
  return (
    r !== null &&
    Object.keys(r).length === names.length &&
    names.every((k) => typeof own(r, k) === 'string' && PIN_FORMATS[k].test(own(r, k) as string))
  );
}

const TOP_KEYS = ['schema', 'profile', 'pins', 'cases'];

/** The verdict of a parsed evidence file, from its records. A saved `verdicts` is not read. */
export function evaluateWorkbookEvidence(value: unknown, expectedPins: unknown): WorkbookCheck {
  const gaps: Gap[] = [];
  const top = rec(value);
  const keys = top === null ? [] : Object.keys(top).filter((k) => k !== 'verdicts');
  if (own(top, 'schema') !== EVIDENCE_SCHEMA) gaps.push({ code: 'schema-mismatch' });
  if (top !== null && (keys.length !== TOP_KEYS.length || !TOP_KEYS.every((k) => keys.includes(k))))
    gaps.push({ code: 'schema-mismatch', field: 'top' });
  const profile = rec(own(top, 'profile'));
  if (
    profile === null ||
    Object.keys(profile).length !== 2 ||
    own(profile, 'id') !== PROFILE_ID ||
    own(profile, 'sha256') !== profileSha256()
  )
    gaps.push({ code: 'profile-mismatch' });
  const pins = rec(own(top, 'pins'));
  const want = rec(expectedPins);
  if (
    !pinsComplete(pins) ||
    !pinsComplete(want) ||
    (Object.keys(PIN_FORMATS) as (keyof StudyPins)[]).some((k) => pins[k] !== want[k])
  )
    gaps.push({ code: 'pins-mismatch' });
  const list = own(top, 'cases');
  if (!Array.isArray(list) || list.length > CASE_IDS.length)
    gaps.push({ code: 'schema-mismatch', field: 'cases' });
  const records = Array.isArray(list) ? list.slice(0, CASE_IDS.length) : [];
  const seen: WorkbookCaseId[] = [];
  for (const raw of records) {
    const id = own(rec(raw), 'case');
    if (!isWorkbookCaseId(id) || seen.includes(id)) {
      gaps.push({ code: 'case-unknown' });
      continue;
    }
    seen.push(id);
    const read = readCaseRecord(raw, id);
    if (read.ok) gaps.push(...checkCase(read.record));
    else for (const field of read.fields) gaps.push({ code: 'record-invalid', case: id, field });
  }
  if (seen.some((id, i) => id !== CASE_IDS[i])) gaps.push({ code: 'case-order' });
  for (const id of CASE_IDS) if (!seen.includes(id)) gaps.push({ code: 'case-missing', case: id });
  return { accepted: gaps.length === 0, gaps };
}

/** `evaluateWorkbookEvidence`, and the saved `verdicts` of the file equal to that result. */
export function checkWorkbookEvidence(value: unknown, expectedPins: unknown): WorkbookCheck {
  const check = evaluateWorkbookEvidence(value, expectedPins);
  const saved = own(rec(value), 'verdicts');
  let same = false;
  try {
    same = saved !== undefined && canonicalJson(saved) === canonicalJson(check);
  } catch {
    same = false;
  }
  if (same) return check;
  return {
    accepted: false,
    gaps: [...check.gaps, { code: 'verdict-mismatch', field: 'verdicts' }],
  };
}

/**
 * The result row of each requested case: passed only with no gap of that case. A gap without a
 * case (schema, profile, pins, order, an unknown case) fails every row. A missing case names its
 * case, so a subset run shows its own rows but is never accepted.
 */
export function resultRows(cases: readonly string[], gaps: readonly { readonly case?: string }[]) {
  const global = gaps.some((g) => g.case === undefined);
  return cases.map((c) => ({ case: c, pass: !global && !gaps.some((g) => g.case === c) }));
}
