// The evidence check of the isolated quantity study (server-workbook-calculation tasks 3.7 and
// 8.3; `openspec/changes/workbook-pro-modules/acceptance.md`, case `quantity.manual`; design
// section 6 for the worker group). Development-only. ECMA-376 is silent on server resources.
//
// The study writes exactly `{ schema, profile, pins, cases }`, with one record for each case of the
// catalog, in catalog order, and no other field. A record holds the executor preflight, the run of
// the case (`QuantityRun`, `run.ts`), the supervisor close, the reap code of the executor, the
// worker groups left, whether the store is gone, the elapsed time, the launches and the fault.
//
// The check reads every record strictly: exactly its keys, each of its type and bound. The run must
// survive `copyQuantityRun` unchanged, so its verdict is computed again from fixed codes and
// bounded counts, and it must pass the plan of the variant of its case. The launches of the
// executor, of the run and of the plan must agree. The preflight needs exactly the three
// controllers and a clean reap; the close keeps nothing; the case ends within its deadline and
// leaves no worker group and no store. Only a complete, ordered catalog with zero gaps is accepted.
// A gap holds fixed codes only, never text from the file.
import { CLOSE_KEYS } from '../server-calculation/evidence-shape';
import { FAULT_CODES, pinsComplete, supervisorClean } from '../server-calculation/evidence';
import { PROFILE_ID, WORKBOOK_PROFILE, profileSha256 } from '../server-calculation/profile';
import { PIN_FORMATS, type StudyPins } from '../server-isolation/study-envelope';
import { own, rec } from '../server-limits/json';
import { canonicalJson } from '../server-limits/profile';
import { CASE_IDS, EVIDENCE_SCHEMA, type QuantityCaseId } from './cases';
import { EXPECTED_METRICS } from './fixture';
import {
  QUANTITY_PLANS,
  type QuantityRun,
  type QuantityVariant,
  copyQuantityRun,
  metricMismatches,
} from './metrics';

/** The variant that each case runs. */
export const CASE_VARIANTS: Readonly<Record<QuantityCaseId, QuantityVariant>> = Object.freeze({
  'quantity-manual': 'normal',
  'quantity-recover': 'recover',
});

export type GapCode =
  | 'schema-mismatch'
  | 'profile-mismatch'
  | 'pins-mismatch'
  | 'case-unknown'
  | 'case-missing'
  | 'case-order'
  | 'record-invalid'
  | 'preflight-failed'
  | 'case-fault'
  | 'run-missing'
  | 'run-invalid'
  | 'variant-mismatch'
  | 'steps-mismatch'
  | 'outcome-failed'
  | 'counts-mismatch'
  | 'run-failed'
  | 'launches-mismatch'
  | 'elapsed-invalid'
  | 'supervisor-unclean'
  | 'cleanup-failed';

export interface Gap {
  readonly code: GapCode;
  readonly case?: QuantityCaseId;
  readonly field?: string;
}

export interface QuantityCheck {
  accepted: boolean;
  gaps: Gap[];
}

const TOP_KEYS = ['schema', 'profile', 'pins', 'cases'] as const;
export const RECORD_KEYS = [
  'id',
  'preflight',
  'run',
  'supervisorClose',
  'reap',
  'groupsLeft',
  'disposed',
  'elapsedUs',
  'launches',
  'fault',
] as const;
const PREFLIGHT_KEYS = ['controllers', 'reaped'] as const;

/** The controllers that every case needs, exactly. */
const CONTROLLERS = ['cpu', 'memory', 'pids'] as const;
const MAX_CONTROLLERS = 8;
/** The longest code string of a record. */
const MAX_CODE = 64;
/** The longest elapsed time of a case: its deadline. */
const DEADLINE_MICROS = WORKBOOK_PROFILE.caseDeadlineMs * 1000;

type Rec = Readonly<Record<string, unknown>>;

const isCount = (v: unknown): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= 0;
const isCode = (v: unknown): v is string => typeof v === 'string' && v.length <= MAX_CODE;

/** True when `r` has exactly `keys` as own keys. */
function exact(r: Rec | null, keys: readonly string[]): r is Rec {
  if (r === null) return false;
  const have = Object.keys(r);
  return have.length === keys.length && keys.every((k) => Object.hasOwn(r, k));
}

function sameJson(a: unknown, b: unknown): boolean {
  try {
    return canonicalJson(a) === canonicalJson(b);
  } catch {
    return false;
  }
}

/** One strictly read record. */
interface QuantityRecord {
  readonly id: QuantityCaseId;
  readonly preflight: { readonly controllers: readonly string[]; readonly reaped: string } | null;
  readonly run: unknown;
  readonly supervisorClose: Rec | null;
  readonly reap: string;
  readonly groupsLeft: number | null;
  readonly disposed: boolean;
  readonly elapsedUs: number;
  readonly launches: number;
  readonly fault: string | null;
}

/** The record, or the fixed keys whose value has the wrong type. */
function readRecord(
  raw: unknown
): { ok: true; record: QuantityRecord } | { ok: false; fields: string[] } {
  const r = rec(raw);
  if (!exact(r, RECORD_KEYS)) return { ok: false, fields: ['keys'] };
  const fields: string[] = [];
  const pre = r.preflight;
  if (pre !== null) {
    const p = rec(pre);
    const controllers = own(p, 'controllers');
    if (
      !exact(p, PREFLIGHT_KEYS) ||
      !Array.isArray(controllers) ||
      controllers.length > MAX_CONTROLLERS ||
      !controllers.every(isCode) ||
      !isCode(p.reaped)
    )
      fields.push('preflight');
  }
  if (r.run !== null && rec(r.run) === null) fields.push('run');
  const close = r.supervisorClose;
  if (close !== null) {
    const c = rec(close);
    if (!exact(c, CLOSE_KEYS) || !CLOSE_KEYS.every((k) => isCount(c[k])))
      fields.push('supervisorClose');
  }
  if (!isCode(r.reap)) fields.push('reap');
  if (r.groupsLeft !== null && !isCount(r.groupsLeft)) fields.push('groupsLeft');
  if (typeof r.disposed !== 'boolean') fields.push('disposed');
  if (!isCount(r.elapsedUs)) fields.push('elapsedUs');
  if (!isCount(r.launches)) fields.push('launches');
  if (r.fault !== null && !isCode(r.fault)) fields.push('fault');
  return fields.length > 0 ? { ok: false, fields } : { ok: true, record: r as never };
}

/** The gaps of the run of a case against the plan of its variant. */
function runGaps(id: QuantityCaseId, raw: unknown, gap: (code: GapCode, field?: string) => void) {
  const variant = CASE_VARIANTS[id];
  // The copy keeps only allowlisted codes and bounded counts and computes the verdict again: a run
  // with any other field, code, count or verdict differs from its copy.
  const run: QuantityRun | null = copyQuantityRun(raw);
  if (run === null || !sameJson(run, raw)) return (gap('run-invalid'), null);
  if (run.variant !== variant) return (gap('variant-mismatch'), null);
  const plan: readonly string[] = QUANTITY_PLANS[variant];
  if (run.steps.length !== plan.length || run.steps.some((s, i) => s.step !== plan[i]))
    gap('steps-mismatch');
  // A failed step names its step and its outcome: both allowlisted codes of the copy.
  for (const s of run.steps)
    if (s.outcome !== 'ok') gap('outcome-failed', `${s.step}:${s.outcome}`);
  for (const key of metricMismatches(variant, run.metrics)) gap('counts-mismatch', key);
  if (run.pass !== true) gap('run-failed');
  return run;
}

/** Check one strictly read record against its case. */
function checkRecord(r: QuantityRecord): Gap[] {
  const gaps: Gap[] = [];
  const id = r.id;
  const gap = (code: GapCode, field?: string) =>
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
  const run = r.run === null ? (gap('run-missing'), null) : runGaps(id, r.run, gap);
  // The executor, the run and the plan count the same launches.
  const want = EXPECTED_METRICS[CASE_VARIANTS[id]].launches;
  if (r.launches !== want || (run !== null && run.metrics.launches !== r.launches))
    gap('launches-mismatch');
  if (r.elapsedUs <= 0 || r.elapsedUs > DEADLINE_MICROS) gap('elapsed-invalid');
  if (!supervisorClean(r.supervisorClose)) gap('supervisor-unclean');
  if (r.reap !== 'clean' || r.groupsLeft !== 0 || r.disposed !== true) gap('cleanup-failed');
  return gaps;
}

const isCaseId = (v: unknown): v is QuantityCaseId => (CASE_IDS as readonly unknown[]).includes(v);

/**
 * The verdict of a parsed evidence file against the pins of its run. Accepted only with exactly
 * the top fields, the profile of this checkout, the expected pins, every case of the catalog in
 * order, and zero gaps.
 */
export function checkQuantityEvidence(evidence: unknown, pins: unknown): QuantityCheck {
  const gaps: Gap[] = [];
  try {
    const top = rec(evidence);
    if (own(top, 'schema') !== EVIDENCE_SCHEMA) gaps.push({ code: 'schema-mismatch' });
    if (top === null || !exact(top, TOP_KEYS)) gaps.push({ code: 'schema-mismatch', field: 'top' });
    const profile = rec(own(top, 'profile'));
    if (
      !exact(profile, ['id', 'sha256']) ||
      profile.id !== PROFILE_ID ||
      profile.sha256 !== profileSha256()
    )
      gaps.push({ code: 'profile-mismatch' });
    const have = rec(own(top, 'pins'));
    const want = rec(pins);
    if (
      !pinsComplete(have) ||
      !pinsComplete(want) ||
      (Object.keys(PIN_FORMATS) as (keyof StudyPins)[]).some((k) => have[k] !== want[k])
    )
      gaps.push({ code: 'pins-mismatch' });
    const list = own(top, 'cases');
    if (!Array.isArray(list) || list.length > CASE_IDS.length)
      gaps.push({ code: 'schema-mismatch', field: 'cases' });
    const records = Array.isArray(list) ? list.slice(0, CASE_IDS.length) : [];
    const seen: QuantityCaseId[] = [];
    for (const raw of records) {
      const id = own(rec(raw), 'id');
      if (!isCaseId(id) || seen.includes(id)) {
        gaps.push({ code: 'case-unknown' });
        continue;
      }
      seen.push(id);
      const read = readRecord(raw);
      if (read.ok) gaps.push(...checkRecord(read.record));
      else for (const field of read.fields) gaps.push({ code: 'record-invalid', case: id, field });
    }
    const rank = (id: QuantityCaseId) => CASE_IDS.indexOf(id);
    if (seen.some((id, i) => i > 0 && rank(id) <= rank(seen[i - 1]!)))
      gaps.push({ code: 'case-order' });
    for (const id of CASE_IDS)
      if (!seen.includes(id)) gaps.push({ code: 'case-missing', case: id });
  } catch {
    // A getter or a proxy that throws: the file is not plain data.
    gaps.push({ code: 'schema-mismatch', field: 'top' });
  }
  return { accepted: gaps.length === 0, gaps };
}
