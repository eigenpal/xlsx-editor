// Executed evidence for the selection totals (`subjects.ts`): the two reads of
// `readSelectionTotals`, and the press on the totals in the React and the Vue host. This owner is
// its own group: its check IDs, workbooks and records are its own, so no input of another owner
// changes.
//
// The core checks run on every call, in this process (`core-checks.ts`). The press checks are
// adapter checks: they run only with `browser`, one bounded child process per host with its own
// global DOM (`probe.ts`). Without it, they give no record. No check opens a port.
//
// It fails closed:
// - A subject that the inventory lacks, or holds with other adapters or states, gets no record.
// - A record proves a path only when its observation equals the expected one, which `cases.ts`
//   fixes before the run. A missing observation is the outcome `missing`.
// - Each subject needs, in each state that ran, a verified record and two checks with different
//   expected outcomes.
// - Each harness fault must give its own fixed outcome. A fault run with no observation, or with
//   the expected outcome, detects nothing.
// Records and errors hold only check IDs, constant labels, inventory IDs and digests.

import { createHash } from 'node:crypto';
import { isDeepStrictEqual } from 'node:util';
import {
  EVIDENCE_SCHEMA,
  parseEvidence,
  subjectsOf,
  type Adapter,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import type { Fault, Run, TotalsCheck } from './cases.ts';
import { subjectDrift, TOTALS_SUBJECTS } from './subjects.ts';

const sha = (v: string | Uint8Array) => createHash('sha256').update(v).digest('hex');

/** The outcome code of an observation: `missing` when the check observed nothing. */
export const outcomeCode = (value: unknown): string =>
  value === undefined || value === null
    ? 'missing'
    : 'v-' + sha(JSON.stringify(value)).slice(0, 40);

/** The faults that `run` did not detect in `checks`, as error lines. */
export function undetected(checks: readonly TotalsCheck[], run: Run): string[] {
  const errors: string[] = [];
  for (const k of checks)
    for (const [fault, control] of Object.entries(k.controls) as [Fault, object][])
      if (
        isDeepStrictEqual(control, k.expected) ||
        !isDeepStrictEqual(run.faults[fault]?.[k.check], control)
      )
        errors.push(`selection-totals: undetected ${fault} fault ${k.check}`);
  return errors;
}

/** One executed check, with what it observed and the bytes it ran on. */
export interface TotalsRow {
  readonly check: TotalsCheck;
  readonly actual: unknown;
  readonly input: Uint8Array;
}

/**
 * Bind executed rows to `head`. `ran` names the adapters whose checks ran: the requirements of
 * each subject apply to those only. Exported for the tests.
 */
export function bindRows(
  head: Inventory,
  rows: readonly TotalsRow[],
  ran: readonly Adapter[]
): { records: OutcomeEvidence[]; errors: string[] } {
  const { errors, keys: drifted } = subjectDrift(head);
  const subjects = subjectsOf(head);
  const records: OutcomeEvidence[] = [];
  const seen = new Set<string>();
  for (const { check, actual, input } of rows) {
    const expected = outcomeCode(check.expected);
    const observed = outcomeCode(actual);
    if (observed !== expected) errors.push('selection-totals: unverified ' + check.check);
    const declared = TOTALS_SUBJECTS.find((s) => s.key === check.subject);
    const subject = declared && subjects.get(declared.id);
    if (!declared || !subject || drifted.has(check.subject)) continue;
    if (seen.has(check.check)) {
      errors.push('selection-totals: duplicate record ' + check.check);
      continue;
    }
    seen.add(check.check);
    records.push({
      subject: { kind: subject.kind, id: declared.id },
      fingerprint: subject.fingerprint,
      check: check.check,
      adapter: check.adapter,
      state: check.state,
      inputDigest: sha(JSON.stringify([check.check, check.adapter, check.state, sha(input)])),
      expected,
      actual: observed,
    });
  }
  for (const s of TOTALS_SUBJECTS) {
    if (drifted.has(s.key) || !ran.includes(s.adapter)) continue;
    for (const state of s.states) {
      const mine = records.filter((r) => r.subject.id === s.id && r.state === state);
      if (!mine.some((r) => r.actual === r.expected))
        errors.push(`selection-totals: missing ${s.key} ${state}`);
      if (new Set(mine.map((r) => r.expected)).size < 2)
        errors.push(`selection-totals: no other outcome for ${s.key} ${state}`);
    }
  }
  const parsed = parseEvidence({ schema: EVIDENCE_SCHEMA, records });
  if (!parsed.ok) return { records: [], errors: errors.concat(parsed.errors) };
  return { records: parsed.records, errors };
}

/**
 * Run the selection totals checks against the source of `head`. The core checks always run. Only
 * with `browser`, the React and the Vue host each run their press checks in a child process.
 */
export async function runChecks(
  head: Inventory,
  browser: boolean
): Promise<{ records: OutcomeEvidence[]; errors: string[] }> {
  // The case modules load only here: an import of this file starts nothing.
  const { CORE_CHECKS, HOSTS, PAGE_CHECKS, runProbe, totalsBook } = await import('./cases.ts');
  const { runCoreChecks } = await import('./core-checks.ts');
  const rows: TotalsRow[] = [];
  const errors: string[] = [];
  const ran: Adapter[] = [];
  const add = (adapter: Adapter, checks: readonly TotalsCheck[], run: Run, input: Uint8Array) => {
    ran.push(adapter);
    errors.push(...run.errors, ...undetected(checks, run));
    for (const check of checks) rows.push({ check, actual: run.observed[check.check], input });
  };
  add('core', CORE_CHECKS, runCoreChecks(), totalsBook());
  if (browser)
    for (const host of HOSTS) {
      const checks = PAGE_CHECKS.filter((k) => k.adapter === host);
      add(host, checks, runProbe(host), totalsBook({ error: true }));
    }
  const bound = bindRows(head, rows, ran);
  return { records: bound.records, errors: [...new Set(errors.concat(bound.errors))] };
}
