// The evidence and verdict of the isolated writer study (server-workbook-calculation task 2.3;
// design section 6 for the worker group; validation.md, "Checks to add before release").
// Development-only. ECMA-376 is silent on server resources.
//
// One record per case, in catalog order, in the record shape of the workbook study. The boundary
// of a writer case is the boundary of a workbook case: the same profile, the same outside
// readings and the same worker opens of the same input. So the boundary checks are the workbook
// study's own (`checkCase` of `scripts/server-calculation/evidence.ts`), run on the record under
// the workbook case with the same readings and opens (`BOUNDARY_CASE`); only their boundary gaps
// are kept. This module adds the checks of the writer workload: exact steps and outcomes, exact
// counts, the warm views of each worker, exact launches and an exact event summary. The study
// accepts only with every case of the catalog and zero gaps. The saved verdicts must equal a
// recomputation. A gap field is a fixed code, never text from the file.
import {
  ACTIVATION_PLAN as WORKBOOK_ACTIVATIONS,
  SAMPLE_PLAN as WORKBOOK_SAMPLES,
  type WorkbookCaseId,
} from '../server-calculation/cases';
import {
  type Gap as WorkbookGap,
  type GapCode as WorkbookGapCode,
  type WorkbookCaseRecord,
  checkCase as checkWorkbookCase,
  pinsComplete,
  supervisorClean,
} from '../server-calculation/evidence';
import { readCaseRecord } from '../server-calculation/evidence-shape';
import type { Telemetry } from '../server-calculation/telemetry';
import { PROFILE_ID, profileSha256 } from '../server-calculation/profile';
import { PIN_FORMATS, type StudyPins } from '../server-isolation/study-envelope';
import { own, rec } from '../server-limits/json';
import { canonicalJson } from '../server-limits/profile';
import {
  ACTIVATION_PLAN,
  CASE_IDS,
  CASE_STEPS,
  COUNT_KEYS,
  OUTCOME_CODES,
  SAMPLE_PLAN,
  type WriterCaseId,
  expectedCounts,
  expectedLaunches,
  isWriterCaseId,
} from './cases';
import { telemetryMismatches } from './events';
import type { WriterResult } from './exercise-types';

export const EVIDENCE_SCHEMA = 'server-writer-evidence/1';

/** A writer case record: the workbook record shape, with a writer case and a writer result. */
export interface WriterCaseRecord extends Omit<
  WorkbookCaseRecord,
  'case' | 'exercise' | 'telemetry'
> {
  readonly case: WriterCaseId;
  readonly exercise: WriterResult | null;
  readonly telemetry: Telemetry;
}

/**
 * The workbook case whose outside readings and worker opens are those of each writer case: one
 * cold open read at the load and before the close, or the cold open and the recovery open after
 * a planned loss. A test keeps the reading steps and the open modes of each pair equal.
 */
export const BOUNDARY_CASE: Readonly<Record<WriterCaseId, WorkbookCaseId>> = Object.freeze({
  'edit-receipts': 'stored-values',
  history: 'stored-values',
  'owner-refusal': 'stored-values',
  revocation: 'stored-values',
  recover: 'recover',
});

/** The gaps of the workbook check that concern the boundary, not the workload of its case. */
export const BOUNDARY_CODES: readonly WorkbookGapCode[] = Object.freeze([
  'preflight-failed',
  'case-fault',
  'events-dropped',
  'sample-steps',
  'sample-invalid',
  'sample-unread',
  'sample-inconsistent',
  'limits-mismatch',
  'memory-exceeded',
  'cpu-exceeded',
  'oom-kill',
  'activation-unpaired',
  'activation-modes',
  'open-work-mismatch',
  'open-unread',
  'open-inconsistent',
  'supervisor-unclean',
  'cleanup-failed',
]);

export type GapCode = WorkbookGapCode | 'boundary-plan';

export interface Gap {
  readonly code: GapCode;
  readonly case?: WriterCaseId;
  readonly field?: string;
}

export interface WriterCheck {
  readonly accepted: boolean;
  readonly gaps: readonly Gap[];
}

type GapSink = (code: GapCode, field?: string) => void;

/** True when a case left nothing behind, so the namespace may serve the next case. */
export function caseReusable(r: WriterCaseRecord): boolean {
  return (
    r.reap === 'clean' &&
    r.storeRemoved &&
    r.workerGroupsLeft === 0 &&
    supervisorClean(r.supervisorClose)
  );
}

/** True when the readings and the open modes of a writer case equal those of its workbook case. */
export function boundaryPlanMatches(id: WriterCaseId): boolean {
  const b = BOUNDARY_CASE[id];
  const samples = SAMPLE_PLAN[id];
  const wantSamples = WORKBOOK_SAMPLES[b];
  const opens = ACTIVATION_PLAN[id];
  const wantOpens = WORKBOOK_ACTIVATIONS[b];
  return (
    samples.length === wantSamples.length &&
    samples.every(
      ([step, fresh], i) => step === wantSamples[i]![0] && fresh === wantSamples[i]![1]
    ) &&
    opens.length === wantOpens.length &&
    opens.every((a, i) => a.mode === wantOpens[i]!.mode && a.sample === wantOpens[i]!.sample)
  );
}

/** Steps in order with known outcomes; exact counts; the exercise verdict. */
function exerciseGaps(id: WriterCaseId, x: WriterResult, gap: GapSink) {
  const want = CASE_STEPS[id];
  if (
    x.case !== id ||
    x.steps.length !== want.length ||
    x.steps.some(
      (s, i) => s.step !== want[i] || !(OUTCOME_CODES as readonly string[]).includes(s.outcome)
    )
  )
    gap('steps-mismatch');
  // A failed step names its step and its fixed cause.
  x.steps.forEach((s, i) => {
    if (s.outcome !== 'ok' && s.step === want[i]) {
      const cause = (OUTCOME_CODES as readonly string[]).includes(s.outcome)
        ? s.outcome
        : 'unknown';
      gap('outcome-failed', `${want[i]}:${cause}`);
    }
  });
  const keys = Object.keys(x.counts);
  if (keys.length !== COUNT_KEYS.length || !COUNT_KEYS.every((k) => keys.includes(k)))
    gap('counts-invalid');
  const counts = expectedCounts(id);
  for (const k of COUNT_KEYS) if (own(x.counts, k) !== counts[k]) gap('counts-mismatch', k);
  if (x.pass !== true) gap('exercise-failed');
}

/** Check one strictly read record against the boundary and the workload of its case. */
export function checkCase(r: WriterCaseRecord): Gap[] {
  const gaps: Gap[] = [];
  const id = r.case;
  const gap: GapSink = (code, field) =>
    gaps.push(field === undefined ? { code, case: id } : { code, case: id, field });
  // The boundary: the workbook checks, run under the workbook case of the same readings.
  if (!boundaryPlanMatches(id)) gap('boundary-plan');
  const boundary = checkWorkbookCase({
    ...r,
    case: BOUNDARY_CASE[id],
    exercise: null,
  } as WorkbookCaseRecord);
  for (const g of boundary as readonly WorkbookGap[])
    if (BOUNDARY_CODES.includes(g.code)) gap(g.code, g.field);
  // The workload of the writer case.
  if (r.exercise === null) gap('exercise-missing');
  else exerciseGaps(id, r.exercise, gap);
  const plan = ACTIVATION_PLAN[id];
  r.activations.forEach((a, i) => {
    const want = plan[i];
    if (want !== undefined && a.views !== want.views) gap('views-mismatch', String(i));
  });
  if (r.launches !== expectedLaunches(id)) gap('launches-mismatch');
  for (const k of telemetryMismatches(id, r.telemetry)) gap('telemetry-mismatch', k);
  // Every worker that the executor launched became ready under the supervisor.
  if (r.launches !== r.telemetry.workersReady) gap('telemetry-mismatch', 'launches');
  return gaps;
}

const TOP_KEYS = ['schema', 'profile', 'pins', 'cases'];

/** The verdict of a parsed evidence file, from its records. A saved `verdicts` is not read. */
export function evaluateWriterEvidence(value: unknown, expectedPins: unknown): WriterCheck {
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
  const seen: WriterCaseId[] = [];
  for (const raw of records) {
    const id = own(rec(raw), 'case');
    if (!isWriterCaseId(id) || seen.includes(id)) {
      gaps.push({ code: 'case-unknown' });
      continue;
    }
    seen.push(id);
    // The strict reader of the workbook study: the same record keys and types. It compares the
    // case field with the id that it gets, here the writer case.
    const read = readCaseRecord(raw, id as unknown as WorkbookCaseId);
    if (read.ok) gaps.push(...checkCase(read.record as unknown as WriterCaseRecord));
    else for (const field of read.fields) gaps.push({ code: 'record-invalid', case: id, field });
  }
  // The recognized cases keep the catalog order among themselves. A run of a subset (`--case`)
  // keeps its own rows; each case that it left out is `case-missing`, so it is never accepted.
  const rank = (id: WriterCaseId) => CASE_IDS.indexOf(id);
  if (seen.some((id, i) => i > 0 && rank(id) <= rank(seen[i - 1]!)))
    gaps.push({ code: 'case-order' });
  for (const id of CASE_IDS) if (!seen.includes(id)) gaps.push({ code: 'case-missing', case: id });
  return { accepted: gaps.length === 0, gaps };
}

/** `evaluateWriterEvidence`, and the saved `verdicts` of the file equal to that result. */
export function checkWriterEvidence(value: unknown, expectedPins: unknown): WriterCheck {
  const check = evaluateWriterEvidence(value, expectedPins);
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
