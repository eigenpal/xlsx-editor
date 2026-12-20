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
//
// A save case with a reopen has the boundary of the recovery case: a cold open read at the load,
// a second open on a new worker group read at a fresh reading, and the reading before the close.
// Its second open is `new`, of a delivered copy, read at the `reopen` reading. So the workbook
// checks run on a view of the record with the names of the workbook plan (`boundaryView`), and
// the exact open work of the input is not asked of the copy: the writer checks the work of each
// reopen against the copy that the exercise uploaded (`reopenGaps`). The bytes of the copies
// are counted by three observers: the exercise, the facade and the reopened worker.
import {
  ACTIVATION_PLAN as WORKBOOK_ACTIVATIONS,
  FIXTURE_OPEN_WORK,
  OPEN_FRAME_HEADER_BYTES,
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
  CASE_PLAN,
  OUTCOME_CODES,
  SAMPLE_PLAN,
  SAVE_MAX_OUTPUT_BYTES,
  type WriterCaseId,
  expectedCounts,
  expectedLaunches,
  isWriterCaseId,
} from './cases';
import { telemetryMismatches } from './events';
import type { WriterResult } from './exercise-types';

export const EVIDENCE_SCHEMA = 'server-writer-evidence/2';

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
  'save-unchanged': 'recover',
  'save-stale': 'recover',
  'save-history': 'stored-values',
});

/** The activation indices of a case that open a delivered copy: a `new` open after the first. */
export function reopenIndices(id: WriterCaseId): readonly number[] {
  return ACTIVATION_PLAN[id].flatMap((a, i) => (i > 0 && a.mode === 'new' ? [i] : []));
}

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

export type GapCode = WorkbookGapCode | 'boundary-plan' | 'reopen-work' | 'copy-bytes';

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

/**
 * True when the readings and the open modes of a writer case equal those of its workbook case.
 * A reopen differs only by name: its open is `new` where the workbook open is `recover`, and its
 * fresh reading is `reopen` where the workbook reading is `recover`.
 */
export function boundaryPlanMatches(id: WriterCaseId): boolean {
  const b = BOUNDARY_CASE[id];
  const samples = SAMPLE_PLAN[id];
  const wantSamples = WORKBOOK_SAMPLES[b];
  const opens = ACTIVATION_PLAN[id];
  const wantOpens = WORKBOOK_ACTIVATIONS[b];
  const reopens = reopenIndices(id);
  const reopenSamples = reopens.map((i) => opens[i]!.sample);
  return (
    samples.length === wantSamples.length &&
    samples.every(
      ([step, fresh], i) =>
        fresh === wantSamples[i]![1] &&
        (step === wantSamples[i]![0] ||
          (reopenSamples.includes(i) && step === 'reopen' && wantSamples[i]![0] === 'recover'))
    ) &&
    opens.length === wantOpens.length &&
    opens.every(
      (a, i) =>
        a.sample === wantOpens[i]!.sample &&
        (a.mode === wantOpens[i]!.mode || (reopens.includes(i) && wantOpens[i]!.mode === 'recover'))
    )
  );
}

/**
 * The record as the workbook checks read it: a reading or an open that has the name of the writer
 * plan at its index gets the name of the workbook plan at that index. Any other name stays, so
 * the workbook checks still refuse it. Without a reopen, the names are the same.
 */
function boundaryView(id: WriterCaseId, r: WriterCaseRecord): WorkbookCaseRecord {
  const b = BOUNDARY_CASE[id];
  const samples = r.samples.map((s, i) => {
    const mine = SAMPLE_PLAN[id][i];
    const theirs = WORKBOOK_SAMPLES[b][i];
    return mine !== undefined && theirs !== undefined && s.step === mine[0]
      ? { ...s, step: theirs[0] }
      : s;
  });
  const activations = r.activations.map((a, i) => {
    const mine = ACTIVATION_PLAN[id][i];
    const theirs = WORKBOOK_ACTIVATIONS[b][i];
    return mine !== undefined && theirs !== undefined && a.mode === mine.mode
      ? { ...a, mode: theirs.mode }
      : a;
  });
  return { ...r, case: b, exercise: null, samples, activations } as WorkbookCaseRecord;
}

/** A count of a result, or NaN when it is absent or not a safe integer of at least 0. */
function countOf(x: WriterResult | null, k: string): number {
  const v = x === null ? undefined : own(x.counts, k);
  return typeof v === 'number' && Number.isSafeInteger(v) && v >= 0 ? v : Number.NaN;
}

/**
 * The bytes of the copies. Each copy is at most one chunk of `SAVE_MAX_OUTPUT_BYTES` and holds at
 * least one byte. Every copy of a case with a reopen is a copy of the same revision of the same
 * file, so the copies have the length of the reopened one. A case without saves has no bytes.
 * The facade counts are compared with these in `exerciseGaps` (`expectedCounts`).
 */
function copyBytesGaps(id: WriterCaseId, x: WriterResult, gap: GapSink) {
  const p = CASE_PLAN[id];
  const copy = countOf(x, 'copyBytes');
  const reopen = countOf(x, 'reopenBytes');
  if (!(copy >= p.saves && copy <= p.saves * SAVE_MAX_OUTPUT_BYTES)) gap('copy-bytes', 'copyBytes');
  const reopenOk = p.reopens === 0 ? reopen === 0 : reopen > 0 && copy === p.saves * reopen;
  if (!reopenOk) gap('copy-bytes', 'reopenBytes');
}

/**
 * The open work of each reopen: the worker read the bytes that the exercise uploaded; a copy keeps
 * every part, each an XML part, and every cell of the input (ECMA-376 Part 2, 7.3.2; `x:c`,
 * `CT_Cell`, Part 1, 18.3.1.4); and the accounting relations of an open hold (the frame, every
 * expanded item and the largest decoded part). A gap field names an index and a fixed key.
 */
function reopenGaps(id: WriterCaseId, r: WriterCaseRecord, gap: GapSink) {
  const uploaded = countOf(r.exercise, 'reopenBytes');
  for (const i of reopenIndices(id)) {
    const w = r.activations[i]?.work;
    if (w === undefined) continue; // `activation-modes` refuses a missing open.
    const bad = (k: string) => gap('reopen-work', `${i}:${k}`);
    if (w.compressedBytes !== uploaded) bad('compressedBytes');
    for (const k of ['entries', 'xmlParts', 'cells'] as const)
      if (w[k] !== FIXTURE_OPEN_WORK[k]) bad(k);
    if (
      w.temporaryBytes !==
      OPEN_FRAME_HEADER_BYTES + w.compressedBytes + w.expandedBytes + w.peakXmlDecodeBytes
    )
      bad('temporaryBytes');
    if (!(w.peakXmlDecodeBytes > 0 && w.peakXmlDecodeBytes <= w.expandedBytes))
      bad('peakXmlDecodeBytes');
    if (!(w.parsedElements >= w.cells)) bad('parsedElements');
  }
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
  const counts = expectedCounts(id, {
    copyBytes: countOf(x, 'copyBytes'),
    reopenBytes: countOf(x, 'reopenBytes'),
  });
  for (const k of COUNT_KEYS) if (own(x.counts, k) !== counts[k]) gap('counts-mismatch', k);
  copyBytesGaps(id, x, gap);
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
  const boundary = checkWorkbookCase(boundaryView(id, r));
  const reopens = reopenIndices(id).map((i) => `${i}:`);
  for (const g of boundary as readonly WorkbookGap[]) {
    // The copy is not the input: `reopenGaps` checks the work of a reopen.
    if (g.code === 'open-work-mismatch' && reopens.some((p) => g.field?.startsWith(p) === true))
      continue;
    if (BOUNDARY_CODES.includes(g.code)) gap(g.code, g.field);
  }
  // The names of the writer plan, which the view above gave the workbook checks: a reading or an
  // open with the workbook name of a reopen passed them, and fails here.
  const seen = new Set(gaps.map((g) => g.code));
  const steps = SAMPLE_PLAN[id];
  if (
    !seen.has('sample-steps') &&
    (r.samples.length !== steps.length || r.samples.some((s, i) => s.step !== steps[i]![0]))
  )
    gap('sample-steps');
  const modes = ACTIVATION_PLAN[id];
  if (
    !seen.has('activation-modes') &&
    (r.activations.length !== modes.length ||
      r.activations.some((a, i) => a.mode !== modes[i]!.mode))
  )
    gap('activation-modes');
  reopenGaps(id, r, gap);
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
