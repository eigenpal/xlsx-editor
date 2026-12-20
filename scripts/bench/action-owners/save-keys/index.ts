// Executed evidence for the cleanup of the save key listeners (`listenSaveKey`) of the toolbar
// and the menu bar, in the React and the Vue host. Every subject is an adapter route, so
// `runChecks` runs the probes only with `browser`; without it, it checks the subject list alone
// and gives no record. Each host runs in a bounded child process with its own DOM (`probe.ts`).
//
// It fails closed:
// - A subject that the inventory lacks, or holds with other adapters or states, gets no record.
// - A record proves a route only when its observation equals the expected one, which
//   `cases.ts` fixes before the run. A missing observation is the outcome `missing`.
// - Each subject needs a verified record in each required state, and two checks with different
//   outcomes in each state.
// - The harness fault of a listener that is never removed must change every disposed outcome. A
//   fault run with no observation detects nothing.
// Records and errors hold only check IDs, constant labels, inventory IDs and digests.

import { createHash } from 'node:crypto';
import {
  parseEvidence,
  subjectsOf,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import { SAVE_KEY_SUBJECTS, subjectDrift, type Host } from './subjects.ts';
import type { SaveKeyCheck } from './cases.ts';

const sha = (v: string | Uint8Array) => createHash('sha256').update(v).digest('hex');

/** The outcome code of an observation: `missing` when the check observed nothing. */
export const outcomeCode = (value: unknown): string =>
  value === undefined ? 'missing' : 'v-' + sha(JSON.stringify(value)).slice(0, 40);

/** One executed check, with what it observed and the bytes it ran on. */
export interface SaveKeyRow {
  readonly check: SaveKeyCheck;
  readonly actual: unknown;
  readonly input: Uint8Array;
}

/** Bind executed rows to `head`. Exported for the tests. */
export function bindRows(
  head: Inventory,
  rows: readonly SaveKeyRow[],
  hosts: readonly Host[]
): { records: OutcomeEvidence[]; errors: string[] } {
  const { errors, ids: drifted } = subjectDrift(head);
  const subjects = subjectsOf(head);
  const records: OutcomeEvidence[] = [];
  const seen = new Set<string>();
  for (const { check, actual, input } of rows) {
    const expected = outcomeCode(check.expected);
    const observed = outcomeCode(actual);
    if (observed !== expected) errors.push('save-keys: unverified ' + check.check);
    const subject = subjects.get(check.subject);
    if (drifted.has(check.subject) || !subject) continue;
    if (seen.has(check.check)) {
      errors.push('save-keys: duplicate record ' + check.check);
      continue;
    }
    seen.add(check.check);
    records.push({
      subject: { kind: subject.kind, id: check.subject },
      fingerprint: subject.fingerprint,
      check: check.check,
      adapter: check.host,
      state: check.state,
      inputDigest: sha(JSON.stringify([check.check, check.host, check.state, sha(input)])),
      expected,
      actual: observed,
    });
  }
  for (const s of SAVE_KEY_SUBJECTS) {
    if (drifted.has(s.id) || !hosts.includes(s.host)) continue;
    for (const state of s.states) {
      const mine = records.filter((r) => r.subject.id === s.id && r.state === state);
      if (!mine.some((r) => r.actual === r.expected))
        errors.push(`save-keys: missing ${s.label} ${s.host}/${state}`);
      if (new Set(mine.map((r) => r.expected)).size < 2)
        errors.push(`save-keys: no other outcome for ${s.label} ${state}`);
    }
  }
  const parsed = parseEvidence({ schema: 1, records });
  if (!parsed.ok) return { records: [], errors: errors.concat(parsed.errors) };
  return { records: parsed.records, errors };
}

/** Whether a fault run changed the outcome: a run with no observation did not. */
export const detected = (observed: unknown, expected: unknown): boolean =>
  observed !== undefined && outcomeCode(observed) !== outcomeCode(expected);

/**
 * Run the save key checks against the source of `head`. Only with `browser`: the React and the
 * Vue host each run in a child process. Without it, only the subject list is checked.
 */
export async function runChecks(
  head: Inventory,
  browser: boolean
): Promise<{ records: OutcomeEvidence[]; errors: string[] }> {
  if (!browser) return { records: [], errors: subjectDrift(head).errors };
  // The probe modules load only here: an import of this file starts nothing.
  const cases = await import('./cases.ts');
  const input = cases.saveKeyBook();
  const checks = cases.saveKeyChecks();
  const rows: SaveKeyRow[] = [];
  const errors: string[] = [];
  for (const host of cases.HOSTS) {
    const run = cases.runProbe(host);
    errors.push(...run.errors);
    for (const check of checks.filter((k) => k.host === host)) {
      rows.push({ check, actual: run.observed[check.check], input });
      if (
        cases.CONTROL_CHECKS.includes(check.check) &&
        !detected(run.control[check.check], check.expected)
      )
        errors.push('save-keys: undetected control ' + check.check);
    }
  }
  const bound = bindRows(head, rows, cases.HOSTS);
  return { records: bound.records, errors: [...new Set(errors.concat(bound.errors))] };
}
