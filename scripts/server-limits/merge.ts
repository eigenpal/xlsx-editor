#!/usr/bin/env bun
// Join the evidence parts of the live owners into one evidence file (server-workbook-calculation
// task 1.4). Test-side only. It reads bounded files and writes one new file; it starts nothing.
//
//   bun scripts/server-limits/merge.ts --study <evidence.json> --report <report.json> \
//     --out <merged.json>
//   bun scripts/server-limits/merge.ts --part <part.json> --reap <reap.json> \
//     [--part <part.json> --reap <reap.json>] --out <merged.json>
//
// `--study` takes the evidence file of one limits study (`scripts/server-limits/study.ts`): a
// header with the schema, the profile and the pins of the run, and the two owner parts. `--report`
// takes the `report.json` that the launcher (`scripts/server-isolation/study.ts`) wrote for that
// run, with its outside checks and its reap of the namespace and its siblings. `mergeStudy` refuses
// unless the report shows a complete, passing run of exactly the fixed case list, with a clean
// reap, and the header, the parts and the report name the same profile and pins.
//
// The separate form takes each `--part` with the reap report of the runner for its namespace.
// The output must not exist. Exit codes: 0 merged, 1 refused (the gaps are printed), 2 usage.
import { writeFileSync } from 'node:fs';
import {
  EVIDENCE_SCHEMA,
  STUDY_GUARDS,
  caseRowGaps,
  guardsPassed,
  pinGaps,
  studyReapGaps,
} from './case-check';
import { STUDY_KINDS, type StudyKind } from '../server-isolation/study-envelope';
import { CASE_IDS, CASE_OWNERS, type Gap } from './cases';
import { type JsonRead, type Rec, own, readBoundedJson, rec } from './json';
import { MAX_PART_BYTES, MAX_REAP_BYTES, type MergeResult, mergeParts } from './part';
import { canonicalJson, PROFILE_ID, profileSha256 } from './profile';

export const MERGE_USAGE =
  'usage: bun scripts/server-limits/merge.ts --study <file> --report <file> --out <file>\n' +
  '   or: bun scripts/server-limits/merge.ts --part <file> --reap <file> [--part <file> --reap <file>] --out <file>';

/** The study evidence holds two parts of at most `MAX_PART_BYTES` each, and a short header. */
export const MAX_STUDY_BYTES = 2 * MAX_PART_BYTES + 64 * 1024;
export const MAX_REPORT_BYTES = 256 * 1024;

/** The study kind of the launcher, its namespace verdict and the sibling namespaces it reaps. */
const STUDY_KIND: StudyKind = 'limits';
const STUDY_OWNERS = [...new Set(Object.values(CASE_OWNERS))];
export type MergeArgs =
  | { ok: true; mode: 'parts'; parts: { part: string; reap: string }[]; out: string }
  | { ok: true; mode: 'study'; study: string; report: string; out: string }
  | { ok: false };

function isValue(v: string | undefined): v is string {
  return v !== undefined && v !== '' && !v.startsWith('--');
}

export function parseMergeArgs(argv: readonly string[]): MergeArgs {
  const parts: { part: string; reap: string }[] = [];
  let out: string | undefined;
  let study: string | undefined;
  let report: string | undefined;
  for (let i = 0; i < argv.length;) {
    const name = argv[i];
    const value = argv[i + 1];
    if (!isValue(value)) return { ok: false };
    if (name === '--part') {
      const reap = argv[i + 3];
      if (argv[i + 2] !== '--reap' || !isValue(reap)) return { ok: false };
      parts.push({ part: value, reap });
      i += 4;
    } else if (name === '--out' && out === undefined) {
      out = value;
      i += 2;
    } else if (name === '--study' && study === undefined) {
      study = value;
      i += 2;
    } else if (name === '--report' && report === undefined) {
      report = value;
      i += 2;
    } else return { ok: false };
  }
  if (out === undefined) return { ok: false };
  if (study !== undefined || report !== undefined) {
    if (study === undefined || report === undefined || parts.length > 0) return { ok: false };
    return { ok: true, mode: 'study', study, report, out };
  }
  if (parts.length === 0 || parts.length > 8) return { ok: false };
  return { ok: true, mode: 'parts', parts, out };
}

function sameJson(a: unknown, b: unknown): boolean {
  if (a === undefined || b === undefined) return false;
  try {
    return canonicalJson(a) === canonicalJson(b);
  } catch {
    return false;
  }
}

/**
 * Gaps of the launcher report of one study. It must show the expected kind in a fresh
 * namespace, the profile of this checkout, the six pins of the study header, both envelope groups
 * verified from outside, a zero supervisor exit, results for exactly the selected study
 * cases in catalog order, all passed, the evidence read and accepted by the launcher, the store
 * removed, no unexpected output, no error, and a clean reap of the namespace and of exactly its
 * sibling namespaces.
 */
export function reportGaps(
  report: Rec | null,
  header: { profile: unknown; pins: unknown },
  kind: StudyKind = STUDY_KIND
): Gap[] {
  const cases: readonly string[] = STUDY_KINDS[kind].cases;
  if (report === null) return [{ code: 'report-unreadable', field: 'report' }];
  const gaps: Gap[] = [];
  const fail = (field: string) => gaps.push({ code: 'report-failed', field: `report.${field}` });
  if (own(report, 'kind') !== kind) fail('kind');
  if (own(report, 'namespace') !== 'fresh') fail('namespace');
  // The launcher runs only when every study guard holds (`studyGuards`).
  if (!guardsPassed(rec(own(report, 'guards')), STUDY_GUARDS)) fail('guards');
  if (Object.hasOwn(report, 'error')) fail('error');
  if (!sameJson(own(report, 'profile'), header.profile)) fail('profile');
  if (!sameJson(own(report, 'pins'), header.pins)) {
    gaps.push({ code: 'pins-mismatch', field: 'report.pins' });
  }
  const envelope = rec(own(report, 'envelope'));
  for (const group of ['parent', 'work']) {
    if (own(envelope, group) !== 'verified') fail(`envelope.${group}`);
  }
  if (own(report, 'supervisorExit') !== 0) fail('supervisorExit');
  if (own(report, 'results') !== 'read') fail('results');
  if (own(report, 'evidence') !== 'read') fail('evidence');
  if (own(report, 'storeRemoved') !== true) fail('storeRemoved');
  if (own(report, 'unexpectedOutputs') !== 0) fail('unexpectedOutputs');
  const n = cases.length;
  const check = rec(own(report, 'check'));
  if (
    own(check, 'ok') !== true ||
    own(check, 'reason') !== null ||
    own(check, 'passed') !== n ||
    own(check, 'total') !== n ||
    own(check, 'expected') !== n
  ) {
    fail('check');
  }
  if (own(report, 'passed') !== n || own(report, 'total') !== n) fail('passed');
  const rows = own(report, 'cases');
  const listed =
    Array.isArray(rows) &&
    rows.length === n &&
    rows.every((row, i) => {
      const r = rec(row);
      return own(r, 'case') === cases[i] && own(r, 'pass') === true;
    });
  if (!listed) fail('cases');
  gaps.push(...studyReapGaps(rec(own(report, 'reap')), 'reap'));
  return gaps;
}

/**
 * Merge the evidence of one limits study with the launcher report of its run. The header names
 * the schema, the profile of this checkout and well formed pins; it holds exactly one part of each
 * owner, each with the header profile and pins. The report passes `reportGaps`. The launcher reap
 * then stands for both parts in `mergeParts`, and every merged case must pass its own checks.
 */
export function mergeStudy(study: JsonRead, report: JsonRead): MergeResult {
  if (!study.ok) return { ok: false, gaps: [{ code: 'evidence-unreadable', field: study.reason }] };
  if (!report.ok) {
    return { ok: false, gaps: [{ code: 'report-unreadable', field: report.reason }] };
  }
  const gaps: Gap[] = [];
  const top = rec(study.value);
  if (own(top, 'schema') !== EVIDENCE_SCHEMA)
    gaps.push({ code: 'schema-mismatch', field: 'schema' });
  const profile = rec(own(top, 'profile'));
  if (profile === null || typeof own(profile, 'id') !== 'string') {
    gaps.push({ code: 'profile-unpinned', field: 'profile' });
  } else if (
    Object.keys(profile).length !== 2 ||
    own(profile, 'id') !== PROFILE_ID ||
    own(profile, 'sha256') !== profileSha256()
  ) {
    gaps.push({ code: 'profile-mismatch', field: 'profile' });
  }
  const pins = rec(own(top, 'pins'));
  gaps.push(...pinGaps(pins));
  const list = own(top, 'parts');
  if (!Array.isArray(list) || list.length !== STUDY_OWNERS.length) {
    gaps.push({ code: 'schema-mismatch', field: 'parts' });
    return { ok: false, gaps };
  }
  // Exactly one part of each owner. Any other owner value stops here, so no value of the input
  // reaches a gap field.
  const owners = list.map((p) => own(rec(p), 'owner'));
  if (!STUDY_OWNERS.every((o) => owners.filter((x) => x === o).length === 1)) {
    gaps.push({ code: 'part-owner', field: 'parts' });
    return { ok: false, gaps };
  }
  for (const p of list) {
    const part = rec(p);
    const owner = own(part, 'owner') as (typeof STUDY_OWNERS)[number];
    if (!sameJson(own(part, 'profile'), profile)) {
      gaps.push({ code: 'part-conflict', field: `${owner}.profile` });
    }
    if (!sameJson(own(part, 'pins'), pins))
      gaps.push({ code: 'part-conflict', field: `${owner}.pins` });
  }
  gaps.push(...reportGaps(rec(report.value), { profile, pins }));
  if (gaps.length > 0) return { ok: false, gaps };
  // One launcher reap covers the namespace of both parts. The full reap goes to `mergeParts`,
  // which checks it again: never a bare `clean`.
  const reap: JsonRead = { ok: true, value: own(rec(report.value), 'reap') };
  const merged = mergeParts(list.map((p) => ({ part: { ok: true, value: p }, reap })));
  if (!merged.ok) return merged;
  for (const row of merged.evidence.cases as Rec[]) {
    const id = own(row, 'id') as (typeof CASE_IDS)[number];
    if (own(row, 'outcome') !== 'pass')
      gaps.push({ code: 'case-failed', case: id, field: 'outcome' });
    gaps.push(...caseRowGaps(id, row));
  }
  if ((merged.evidence.cases as unknown[]).length !== CASE_IDS.length) {
    for (const id of CASE_IDS) {
      if (!(merged.evidence.cases as Rec[]).some((r) => own(r, 'id') === id)) {
        gaps.push({ code: 'case-missing', case: id });
      }
    }
  }
  return gaps.length > 0 ? { ok: false, gaps } : merged;
}

/** Run the merge for parsed arguments. Writes only when every check passes; never overwrites. */
export function runMerge(args: Extract<MergeArgs, { ok: true }>): {
  code: 0 | 1;
  output: string;
} {
  const merged =
    args.mode === 'study'
      ? mergeStudy(
          readBoundedJson(args.study, MAX_STUDY_BYTES),
          readBoundedJson(args.report, MAX_REPORT_BYTES)
        )
      : mergeParts(
          args.parts.map((p) => ({
            part: readBoundedJson(p.part, MAX_PART_BYTES),
            reap: readBoundedJson(p.reap, MAX_REAP_BYTES),
          }))
        );
  if (!merged.ok) {
    return { code: 1, output: JSON.stringify({ merged: false, gaps: merged.gaps }, null, 1) };
  }
  try {
    writeFileSync(args.out, `${JSON.stringify(merged.evidence, null, 1)}\n`, {
      mode: 0o600,
      flag: 'wx',
    });
  } catch {
    return {
      code: 1,
      output: JSON.stringify({ merged: false, gaps: [{ code: 'output-exists' }] }),
    };
  }
  const cases = (merged.evidence.cases as unknown[]).length;
  return { code: 0, output: JSON.stringify({ merged: true, cases }) };
}

function main(): number {
  const args = parseMergeArgs(process.argv.slice(2));
  if (!args.ok) {
    console.error(MERGE_USAGE);
    return 2;
  }
  const result = runMerge(args);
  console.log(result.output);
  return result.code;
}

if (import.meta.main) process.exit(main());
