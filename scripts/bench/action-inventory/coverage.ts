// Compare the inventory of a head tree with its base, against the outcome evidence of each.
// Coverage comes only from executed checks: a record counts when it verified its outcome
// (`actual === expected`) against the current fingerprint of the subject, for every required
// adapter and state. A static test scan, a renamed test or a recorded call proves nothing here.
// Known gaps stay visible. New gaps, lost checks, changed subjects, changed inputs and stale
// exemptions fail. A missing base makes the relative checks unavailable, never passing, and the
// absolute checks still run.

import {
  INVENTORY_SCHEMA,
  REPORT_SCHEMA,
  type Adapter,
  type CoverageFinding,
  type CoverageReport,
  type Exemption,
  type Inventory,
  type OutcomeEvidence,
  type SourceSymbol,
  type SubjectCoverage,
  type SubjectKind,
  type SubjectState,
  type SubjectStatus,
} from './types.ts';

export interface CoverageInput {
  readonly head: Inventory;
  /** The base inventory, or the reason why it is unavailable. */
  readonly base?: Inventory | { readonly unavailable: string };
  /** Evidence of checks that ran against the head tree. */
  readonly evidence: readonly OutcomeEvidence[];
  /** Evidence of checks that ran against the base tree. Without it, base coverage is unknown. */
  readonly baseEvidence?: readonly OutcomeEvidence[];
  readonly exemptions?: readonly Exemption[];
  /** Today, `YYYY-MM-DD`: an exemption is stale on and after its review date. */
  readonly now: string;
}

interface Subject {
  readonly kind: SubjectKind;
  readonly id: string;
  readonly fingerprint: string;
  readonly adapters: readonly Adapter[];
  readonly states: readonly SubjectState[];
  readonly owner: SourceSymbol;
}

/** Every subject of an inventory by ID: routes, consumer sites and dynamic sites. */
export function subjectsOf(inv: Inventory): Map<string, Subject> {
  const out = new Map<string, Subject>();
  for (const r of inv.routes) out.set(r.id, { kind: 'route', ...pick(r), owner: r.owner });
  for (const c of inv.consumers) out.set(c.id, { kind: 'consumer', ...pick(c), owner: c.site });
  for (const d of inv.dynamic)
    out.set(d.id, {
      kind: 'dynamic',
      id: d.id,
      fingerprint: d.fingerprint,
      adapters: d.adapters,
      states: ['active'],
      owner: d.site,
    });
  return out;
}

function pick(s: {
  id: string;
  fingerprint: string;
  adapters: readonly Adapter[];
  states: readonly SubjectState[];
}): Omit<Subject, 'kind' | 'owner'> {
  return { id: s.id, fingerprint: s.fingerprint, adapters: s.adapters, states: s.states };
}

interface Verification {
  readonly state: 'verified' | 'incomplete' | 'failed' | 'none' | 'stale';
  readonly missing: string[];
  readonly checks: string[];
  readonly failing: string[];
}

function byId(records: readonly OutcomeEvidence[]): Map<string, OutcomeEvidence[]> {
  const out = new Map<string, OutcomeEvidence[]>();
  for (const r of records) {
    const list = out.get(r.subject.id) ?? [];
    list.push(r);
    out.set(r.subject.id, list);
  }
  return out;
}

/** How far the records verify one subject at its current fingerprint. */
export function verify(subject: Subject, records: readonly OutcomeEvidence[]): Verification {
  const own = records.filter((r) => r.subject.kind === subject.kind);
  const current = own.filter((r) => r.fingerprint === subject.fingerprint);
  const failing = [
    ...new Set(current.filter((r) => r.actual !== r.expected).map((r) => r.check)),
  ].sort();
  const passing = current.filter((r) => r.actual === r.expected);
  const have = new Set(passing.map((r) => `${r.adapter}/${r.state}`));
  const missing: string[] = [];
  for (const a of subject.adapters)
    for (const s of subject.states) if (!have.has(`${a}/${s}`)) missing.push(`${a}/${s}`);
  const checks = [...new Set(passing.map((r) => r.check))].sort();
  let state: Verification['state'];
  if (failing.length > 0) state = 'failed';
  else if (missing.length === 0) state = 'verified';
  else if (passing.length > 0) state = 'incomplete';
  else if (own.length > 0) state = 'stale';
  else state = 'none';
  return { state, missing, checks, failing };
}

function scopeMatches(scope: string, id: string): boolean {
  return scope.endsWith('*') ? id.startsWith(scope.slice(0, -1)) : scope === id;
}

/** True when an exemption is in force for the subject: in scope, not past review, same fingerprint. */
function exempts(
  e: Exemption,
  subject: Subject,
  now: string,
  allows: Exemption['allows']
): boolean {
  if (e.allows !== allows || !scopeMatches(e.scope, subject.id) || e.reviewBy <= now) return false;
  return e.fingerprint === undefined || e.fingerprint === subject.fingerprint;
}

const recordKey = (r: OutcomeEvidence): string =>
  `${r.subject.kind}|${r.subject.id}|${r.check}|${r.adapter}|${r.state}`;

/** Compare a head inventory with its base, against the evidence of each. */
export function compareCoverage(input: CoverageInput): CoverageReport {
  const { head, now } = input;
  const exemptions = input.exemptions ?? [];
  const findings: CoverageFinding[] = [];
  const fail = (code: CoverageFinding['code'], subject: string, detail?: string): void => {
    findings.push(
      detail === undefined
        ? { code, severity: 'fail', subject }
        : { code, severity: 'fail', subject, detail }
    );
  };
  let base: Inventory | undefined;
  let baseStatus: CoverageReport['base'];
  if (!input.base) baseStatus = { status: 'unavailable', reason: 'no-base-inventory' };
  else if ('unavailable' in input.base)
    baseStatus = { status: 'unavailable', reason: input.base.unavailable };
  else if (input.base.schema !== INVENTORY_SCHEMA)
    baseStatus = { status: 'unavailable', reason: 'schema-mismatch' };
  else if (!input.base.complete) baseStatus = { status: 'unavailable', reason: 'base-incomplete' };
  else {
    base = input.base;
    baseStatus = { status: 'available', revision: base.revision, treeDigest: base.treeDigest };
  }
  if (!head.complete) fail('incomplete-inventory', head.revision, `${head.skipped.length}`);

  const headSubjects = subjectsOf(head);
  const baseSubjects = base ? subjectsOf(base) : new Map<string, Subject>();
  const headRecords = byId(input.evidence);
  const baseRecords = input.baseEvidence ? byId(input.baseEvidence) : undefined;
  const subjects: SubjectCoverage[] = [];

  for (const s of headSubjects.values()) {
    const v = verify(s, headRecords.get(s.id) ?? []);
    let status: SubjectStatus;
    const allows = s.kind === 'dynamic' ? 'dynamic-site' : 'missing-coverage';
    const exempt = exemptions.some((e) => exempts(e, s, now, allows));
    const prior = baseSubjects.get(s.id);
    const priorVerified =
      prior !== undefined &&
      baseRecords !== undefined &&
      verify(prior, baseRecords.get(s.id) ?? []).state === 'verified';
    if (v.state === 'failed') {
      status = 'failed';
      for (const c of v.failing) fail('failed-outcome', s.id, c);
    } else if (v.state === 'verified') status = 'verified';
    else if (exempt) status = 'exempt';
    else if (v.state === 'stale') {
      status = 'changed-unverified';
      fail('changed-unverified', s.id);
    } else if (!base) status = v.state === 'incomplete' ? 'incomplete' : 'unverified';
    else if (!prior) {
      status = 'new-omission';
      fail(s.kind === 'dynamic' ? 'new-dynamic-site' : 'new-omission', s.id);
    } else if (priorVerified) {
      status = prior.fingerprint !== s.fingerprint ? 'changed-unverified' : 'lost-coverage';
      fail(status, s.id);
    } else if (prior.fingerprint !== s.fingerprint) {
      // A known gap whose subject changed: the change itself has no check. It fails like any
      // other changed subject, so an unverified subject cannot change silently.
      status = 'changed-unverified';
      fail(status, s.id);
    } else status = v.state === 'incomplete' ? 'incomplete' : 'known-gap';
    subjects.push({
      kind: s.kind,
      id: s.id,
      status,
      missing: v.missing,
      checks: v.checks,
      owner: s.owner,
    });
  }

  // Evidence that names no current subject is obsolete; two answers for one check conflict.
  const seen = new Map<string, OutcomeEvidence>();
  for (const r of input.evidence) {
    if (!headSubjects.has(r.subject.id)) fail('obsolete-evidence', r.subject.id, r.check);
    const k = recordKey(r);
    const prior = seen.get(k);
    if (
      prior &&
      (prior.actual !== r.actual ||
        prior.inputDigest !== r.inputDigest ||
        prior.fingerprint !== r.fingerprint)
    )
      fail('duplicate-evidence', r.subject.id, r.check);
    seen.set(k, r);
  }
  if (base && input.baseEvidence) {
    for (const r of input.baseEvidence) {
      const s = headSubjects.get(r.subject.id);
      if (r.actual !== r.expected) continue;
      const now_ = seen.get(recordKey(r));
      if (!now_) {
        // Deleting the handler and the check together still loses a verified result.
        fail('lost-check', r.subject.id, r.check);
        continue;
      }
      if (!s) continue; // Already reported as obsolete evidence above.
      if (
        now_.inputDigest !== r.inputDigest &&
        !exemptions.some((e) => exempts(e, s, now, 'changed-input'))
      )
        fail('changed-input', r.subject.id, r.check);
      if (
        now_.expected !== r.expected &&
        !exemptions.some((e) => exempts(e, s, now, 'changed-expectation'))
      )
        fail('changed-expectation', r.subject.id, r.check);
    }
  }
  if (base) {
    for (const id of baseSubjects.keys())
      if (!headSubjects.has(id))
        findings.push({ code: 'removed-subject', severity: 'info', subject: id });
    const prior = new Map(base.warnings.map((w) => [w.id, w.fingerprint]));
    for (const w of head.warnings)
      if (prior.get(w.id) !== w.fingerprint)
        findings.push({ code: 'new-warning', severity: 'warn', subject: w.id });
  }
  for (const e of exemptions) {
    const live = [...headSubjects.values()].filter((s) => scopeMatches(e.scope, s.id));
    const stale =
      e.reviewBy <= now ||
      live.length === 0 ||
      (e.fingerprint !== undefined && !live.some((s) => s.fingerprint === e.fingerprint));
    if (stale) fail('stale-exemption', e.scope, e.allows);
  }

  findings.sort((a, b) =>
    a.severity !== b.severity
      ? ['fail', 'warn', 'info'].indexOf(a.severity) - ['fail', 'warn', 'info'].indexOf(b.severity)
      : a.subject < b.subject
        ? -1
        : a.subject > b.subject
          ? 1
          : 0
  );
  subjects.sort((a, b) => (a.id < b.id ? -1 : a.id > b.id ? 1 : 0));
  const totals = Object.fromEntries(STATUSES.map((s) => [s, 0])) as Record<SubjectStatus, number>;
  for (const s of subjects) totals[s.status] += 1;
  const failed = findings.some((f) => f.severity === 'fail');
  return {
    schema: REPORT_SCHEMA,
    head: { revision: head.revision, treeDigest: head.treeDigest },
    base: baseStatus,
    baseEvidence: input.baseEvidence ? 'available' : 'unavailable',
    verdict: failed
      ? 'fail'
      : baseStatus.status === 'unavailable' || !input.baseEvidence
        ? 'incomplete'
        : 'pass',
    subjects,
    findings,
    totals,
  };
}

const STATUSES: readonly SubjectStatus[] = [
  'verified',
  'incomplete',
  'failed',
  'known-gap',
  'new-omission',
  'changed-unverified',
  'lost-coverage',
  'exempt',
  'unverified',
];
