// Live evidence of the failure harness (server-workbook-calculation task 1.4), and its
// fail-closed check. Sources: validation.md, "Checks to add before release" (hard boundary,
// cgroup values read from outside, `oom_kill` for the memory case, gaps for missing isolation,
// missing evidence and skipped cases), design.md section 6 and diagnostics.md.
//
// `merge.ts` joins the parts of the live owners into one evidence file. This module checks it:
// - the schema and the pinned profile (`PROFILE_ID`, `profileSha256()`),
// - the pins: the commit of this checkout and the file hashes that the producer computed,
// - the preflight: raw cgroup text of the parent, work and worker groups, read from outside,
//   compared with the profile; the executor controllers and its clean namespace reap,
// - each live run: a known owner, clean executor reaps inside the study and a clean reap of its
//   namespace by the launcher after it ended,
// - the three task 1.3 probe reports, through `checkResults` of `live-probe.ts`, each pinned to
//   the same commit, system call profile, image and Node.js version. The test probe holds the
//   network and child creation denial cases inside the worker,
// - each case of `CASE_IDS`, exactly once, with no skip, through `checkCase`,
// - the diagnostic summary of each case, read by `readBridgeSummary` (task 8.1), as its own gap.
// A missing part is a gap. A gap is never a pass. The result holds fixed codes, field names and
// counts only, so no value of the input reaches the report.
import { TRUSTED_PAYLOADS, isTrustedPayload } from '../server-isolation/build-bundles';
import { PROBE_CASES, type ResultRow, checkResults } from '../server-isolation/live-probe';
import {
  EVIDENCE_SCHEMA,
  SHARED_PINS,
  caseRowCheck,
  guardsPassed,
  HOST_GUARDS,
  type DiagnosticsState,
  pinGaps,
  preflightGaps,
  producerRowGaps,
  reapGaps,
} from './case-check';
import { CASE_IDS, CASE_OWNERS, type CaseId, type Gap } from './cases';
import { type JsonRead, type Rec, own, rec } from './json';
import { PROFILE_ID, profileSha256 } from './profile';

export * from './case-check';
export { readBoundedJson, type JsonRead } from './json';

export const MAX_EVIDENCE_BYTES = 1024 * 1024;
export const MAX_PROBE_REPORT_BYTES = 256 * 1024;
const MAX_CASES = 32;
const MAX_RUNS = 8;
/** The row cap of `live-probe.ts` result files. */
const MAX_PROBE_ROWS = 64;
const TRUSTED_PAYLOAD_NAMES = Object.keys(TRUSTED_PAYLOADS);

export interface CheckContext {
  /** The commit that the harness runs at. The evidence must name the same commit. */
  readonly expectedCommit: string | null;
  /** Tracked files differ from that commit. The evidence then cannot pin the run. */
  readonly treeDirty: boolean;
  /** The parsed 1.3 probe reports, or read failures. */
  readonly probeReports: readonly JsonRead[];
}

export interface CaseVerdict {
  readonly id: CaseId;
  readonly pass: boolean;
  readonly gaps: number;
  /**
   * The diagnostics of the case, kept apart from its containment verdict: complete, a valid
   * interrupted trace (diagnostics.md, "Explain invalidation and memory"), none for a case
   * without a supervisor run, or a gap.
   */
  readonly diagnostics: DiagnosticsState;
}

export interface EvidenceCheck {
  readonly accepted: boolean;
  readonly gaps: readonly Gap[];
  readonly cases: readonly CaseVerdict[];
  readonly probes: { readonly read: number; readonly passed: number };
}

function checkPins(pins: Rec | null, ctx: CheckContext, gaps: Gap[]): void {
  gaps.push(...pinGaps(pins));
  if (pins === null) return;
  if (ctx.expectedCommit === null) gaps.push({ code: 'pins-mismatch', field: 'commit-unknown' });
  else if (own(pins, 'commit') !== ctx.expectedCommit) {
    gaps.push({ code: 'pins-mismatch', field: 'pins.commit' });
  }
  if (ctx.treeDirty) gaps.push({ code: 'tree-dirty' });
}

/**
 * Every case owner ran, each once, and the reap of its namespace after the run was clean. The
 * failure producer gives the preflight of its lowered workers. Returns each owner's preflight.
 */
function checkRuns(value: unknown, gaps: Gap[]): Map<string, Rec | null> {
  const preflights = new Map<string, Rec | null>();
  if (!Array.isArray(value) || value.length === 0 || value.length > MAX_RUNS) {
    gaps.push({ code: 'schema-mismatch', field: 'runs' });
    return preflights;
  }
  const owners = new Set(Object.values(CASE_OWNERS));
  const seen = new Set<string>();
  for (const row of value) {
    const r = rec(row);
    const owner = own(r, 'owner');
    if (typeof owner !== 'string' || !owners.has(owner as never)) {
      gaps.push({ code: 'run-unknown', field: 'runs.owner' });
      continue;
    }
    if (seen.has(owner)) {
      gaps.push({ code: 'run-unknown', field: `runs.${owner}.repeated` });
      continue;
    }
    seen.add(owner);
    // Both reaps: the executor closes inside the study, and the launcher after it ended.
    if (own(r, 'reapClean') !== true) gaps.push({ code: 'reap-unclean', field: `runs.${owner}` });
    if (own(r, 'supervisorReap') !== 'clean') {
      gaps.push({ code: 'reap-unclean', field: `runs.${owner}.supervisor` });
    }
    // A study with lowered workers keeps its own preflight. It must match what ran.
    const pre = own(r, 'preflight');
    if (pre !== undefined || owner === 'failure-producer') {
      for (const g of preflightGaps(rec(pre ?? null), owner === 'failure-producer')) {
        gaps.push({ ...g, field: `runs.${owner}.${g.field ?? 'preflight'}` });
      }
      preflights.set(owner, rec(pre ?? null));
    }
  }
  for (const owner of owners) {
    if (!seen.has(owner)) gaps.push({ code: 'run-missing', field: `runs.${owner}` });
  }
  return preflights;
}

/**
 * The launcher fields of one probe report, independent of its own verdict. A report is the
 * `report.json` of `host-run.ts` for `probePlan` (`live-probe.ts`). It must show a fresh namespace,
 * every host guard true, no error, results read, a check that is consistent with the rows and
 * passing, the store removed, all six pins well formed, a zero supervisor exit and a reap with
 * every clean field. A report that contradicts itself is a gap, never a pass.
 */
function probeReportGaps(report: Rec, payload: keyof typeof PROBE_CASES, rows: number): Gap[] {
  const gaps: Gap[] = [];
  const fail = (field: string) => gaps.push({ code: 'probe-failed', field: `${payload}.${field}` });
  if (own(report, 'namespace') !== 'fresh') fail('namespace');
  if (Object.hasOwn(report, 'error')) fail('error');
  if (!guardsPassed(rec(own(report, 'guards')), HOST_GUARDS)) fail('guards');
  if (own(report, 'results') !== 'read') fail('results');
  if (own(report, 'storeRemoved') !== true) fail('storeRemoved');
  if (own(report, 'supervisorExit') !== 0) fail('supervisorExit');
  const n = PROBE_CASES[payload].length;
  const check = rec(own(report, 'check'));
  if (
    own(check, 'ok') !== true ||
    own(check, 'reason') !== null ||
    own(check, 'passed') !== n ||
    own(check, 'total') !== n ||
    own(check, 'expected') !== n ||
    own(report, 'passed') !== n ||
    own(report, 'total') !== n ||
    rows !== n
  ) {
    fail('check');
  }
  for (const g of pinGaps(rec(own(report, 'pins')))) fail(g.field ?? 'pins');
  const reap = rec(own(report, 'reap'));
  // A probe has no sibling namespace.
  if (own(reap, 'siblings') !== undefined) fail('reap.siblings');
  for (const g of reapGaps(reap, 'reap')) fail(g.field ?? 'reap');
  return gaps;
}

/**
 * Check the three probe reports of task 1.3 (`live-probe.ts` writes `report.json`). Each payload
 * appears exactly once. Its rows pass `checkResults` of the probe itself again here, with its
 * exact case list, diagnostic summary and worker meter, so the stored verdict is never trusted.
 * The launcher fields must agree (`probeReportGaps`), and the pins that every run shares must
 * equal those of the evidence.
 */
export function checkProbeReports(
  reports: readonly JsonRead[],
  gaps: Gap[],
  pins: Rec | null = null
): { read: number; passed: number } {
  const seen = new Set<string>();
  let read = 0;
  let passed = 0;
  for (const r of reports) {
    if (!r.ok) {
      gaps.push({ code: 'probe-report-unreadable', field: r.reason });
      continue;
    }
    read++;
    const report = rec(r.value);
    const payload = own(report, 'payload');
    if (report === null || typeof payload !== 'string' || !isTrustedPayload(payload)) {
      gaps.push({ code: 'probe-failed', field: 'payload' });
      continue;
    }
    if (seen.has(payload)) {
      gaps.push({ code: 'probe-failed', field: `${payload}.repeated` });
      continue;
    }
    seen.add(payload);
    const rows = own(report, 'cases');
    const shaped =
      Array.isArray(rows) &&
      rows.length <= MAX_PROBE_ROWS &&
      rows.every((row) => {
        const x = rec(row);
        return typeof own(x, 'case') === 'string' && typeof own(x, 'pass') === 'boolean';
      });
    if (!shaped) {
      gaps.push({ code: 'probe-failed', field: `${payload}.cases` });
      continue;
    }
    const before = gaps.length;
    const verdict = checkResults(rows as ResultRow[], payload);
    if (!verdict.ok) gaps.push({ code: 'probe-failed', field: `${payload}.${verdict.reason}` });
    gaps.push(...probeReportGaps(report, payload, rows.length));
    // A probe runs its own bundles, so only the pins that every run shares must be equal.
    const probePins = rec(own(report, 'pins'));
    const pinned = SHARED_PINS.every(
      (name) => typeof own(pins, name) === 'string' && own(probePins, name) === own(pins, name)
    );
    if (!pinned) gaps.push({ code: 'pins-mismatch', field: `${payload}.pins` });
    if (gaps.length === before) passed++;
  }
  for (const payload of TRUSTED_PAYLOAD_NAMES) {
    if (!seen.has(payload)) gaps.push({ code: 'probe-report-missing', field: payload });
  }
  return { read, passed };
}

/** Check one parsed evidence file. Every gap is reported; `accepted` needs zero gaps. */
export function checkEvidence(value: unknown, ctx: CheckContext): EvidenceCheck {
  const gaps: Gap[] = [];
  const top = rec(value);
  if (top === null || own(top, 'schema') !== EVIDENCE_SCHEMA) {
    gaps.push({ code: 'schema-mismatch', field: 'schema' });
  }
  const profile = rec(own(top, 'profile'));
  const id = own(profile, 'id');
  const sha = own(profile, 'sha256');
  if (typeof id !== 'string' || typeof sha !== 'string') {
    gaps.push({ code: 'profile-unpinned', field: 'profile' });
  } else if (id !== PROFILE_ID || sha !== profileSha256()) {
    gaps.push({ code: 'profile-mismatch', field: 'profile' });
  }
  checkPins(rec(own(top, 'pins')), ctx, gaps);
  gaps.push(...preflightGaps(rec(own(top, 'preflight'))));
  const preflights = checkRuns(own(top, 'runs'), gaps);
  const probes = checkProbeReports(ctx.probeReports, gaps, rec(own(top, 'pins')));

  const cases: CaseVerdict[] = [];
  const list = own(top, 'cases');
  const rows = Array.isArray(list) ? list : [];
  if (!Array.isArray(list) || list.length > MAX_CASES) {
    gaps.push({ code: 'schema-mismatch', field: 'cases' });
  }
  const byId = new Map<CaseId, Rec>();
  for (const row of rows.slice(0, MAX_CASES)) {
    const r = rec(row);
    const cid = own(r, 'id');
    if (typeof cid !== 'string' || !(CASE_IDS as readonly string[]).includes(cid)) {
      gaps.push({ code: 'case-unknown' });
      continue;
    }
    if (byId.has(cid as CaseId)) {
      gaps.push({ code: 'case-repeated', case: cid as CaseId });
      continue;
    }
    byId.set(cid as CaseId, r as Rec);
  }
  for (const cid of CASE_IDS) {
    const r = byId.get(cid);
    const before = gaps.length;
    let diagnostics: DiagnosticsState = 'gap';
    if (r === undefined) {
      gaps.push({ code: 'case-missing', case: cid });
    } else {
      const outcome = own(r, 'outcome');
      if (outcome === 'skipped') gaps.push({ code: 'case-skipped', case: cid });
      else if (outcome !== 'pass') gaps.push({ code: 'case-failed', case: cid, field: 'outcome' });
      // The recorded outcome never replaces the checks: a `pass` still needs its evidence.
      const checked = caseRowCheck(cid, r);
      gaps.push(...checked.gaps);
      // The failure producer's readings and steps must agree with the preflight of its run.
      if (CASE_OWNERS[cid] === 'failure-producer') {
        gaps.push(...producerRowGaps(cid, r, preflights.get('failure-producer') ?? null));
      }
      diagnostics = checked.diagnostics;
    }
    cases.push({ id: cid, pass: gaps.length === before, gaps: gaps.length - before, diagnostics });
  }
  return { accepted: gaps.length === 0, gaps, cases, probes };
}
