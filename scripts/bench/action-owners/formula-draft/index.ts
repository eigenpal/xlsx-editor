// Executed evidence for the live help of an open formula edit (`subjects.ts`): the grid gestures
// that write a reference, F4 and the keys of the function list, the pointer over the marked text
// and over the list, and the listeners behind them. This owner is its own group: its check IDs,
// workbook and records are its own, so no input of another owner changes.
//
// The core checks run on every call, in this process, in a DOM window of their own
// (`core-checks.ts`). The adapter checks run only with `browser`, in two bounded child processes for
// each host with their own global DOM (`probe.ts`). Without it, they give no record. No check opens
// a port. A DOM without layout has no real pointer capture, no scroll under a drag and no undo
// list of the page: only a browser shows those.
//
// It fails closed:
// - A subject that the inventory lacks, or holds with other adapters or states, gets no record.
// - A record proves a subject only when its observation equals the expected one, which `cases.ts`
//   fixes before the run. A missing observation is the outcome `missing`.
// - Each fault of a check must change its outcome. A fault run with no observation detects
//   nothing.
// Records and errors hold only check IDs, constant labels, inventory IDs and digests.

import { createHash } from 'node:crypto';
import {
  parseEvidence,
  subjectsOf,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import { detected, outcomeCode } from '../save-keys/index.ts';
import type { DraftCheck } from './cases.ts';
import { HOSTS, subjectDrift, subjectOf } from './subjects.ts';

const sha = (v: string | Uint8Array) => createHash('sha256').update(v).digest('hex');

/** One executed check: what it observed, and what each of its faults gave. */
export interface DraftRow {
  readonly check: DraftCheck;
  readonly actual: unknown;
  readonly faults: Readonly<Record<string, unknown>>;
}

/** Bind executed rows to `head`. Exported for the tests. */
export function bindRows(
  head: Inventory,
  rows: readonly DraftRow[],
  input: string
): { records: OutcomeEvidence[]; errors: string[] } {
  const { errors, ids: drifted } = subjectDrift(head);
  const subjects = subjectsOf(head);
  const records: OutcomeEvidence[] = [];
  for (const { check: k, actual, faults } of rows) {
    const expected = outcomeCode(k.expected);
    const observed = outcomeCode(actual);
    if (observed !== expected) errors.push('formula-draft: unverified ' + k.check);
    for (const fault of k.faults)
      if (!detected(faults[fault], k.expected))
        errors.push(`formula-draft: undetected ${fault} ${k.check}`);
    const declared = subjectOf(k.subject);
    if (!declared?.runtimes.includes(k.runtime) || !declared.states.includes(k.state)) {
      errors.push('formula-draft: not required ' + k.check);
      continue;
    }
    const subject = subjects.get(declared.id);
    if (!subject || drifted.has(declared.id)) continue;
    records.push({
      subject: { kind: subject.kind, id: declared.id },
      fingerprint: subject.fingerprint,
      check: k.check,
      adapter: k.runtime,
      state: k.state,
      inputDigest: sha(JSON.stringify([k.check, k.runtime, k.state, k.body, k.arg, input])),
      expected,
      actual: observed,
    });
  }
  const parsed = parseEvidence({ schema: 1, records });
  if (!parsed.ok) return { records: [], errors: errors.concat(parsed.errors) };
  return { records: parsed.records, errors };
}

/**
 * Run the formula draft checks against the source of `head`. The core checks always run. Only with
 * `browser`, each adapter host runs its checks and its cuts in child processes, one at a time.
 */
export async function runChecks(
  head: Inventory,
  browser: boolean
): Promise<{ records: OutcomeEvidence[]; errors: string[] }> {
  // The case modules load only here: an import of this file starts nothing.
  const { draftBook, hostChecks, runInput } = await import('./cases.ts');
  const { runProbe } = await import('./host-run.ts');
  const { runCoreChecks } = await import('./core-checks.ts');
  const rows: DraftRow[] = [...(await runCoreChecks())];
  const errors: string[] = [];
  for (const host of browser ? HOSTS : []) {
    const run = runProbe(host);
    errors.push(...run.errors);
    for (const check of hostChecks(host)) {
      const { [check.check]: actual } = run.observed;
      rows.push({ check, actual, faults: run.faults[check.check] ?? {} });
    }
  }
  const input = sha(sha(draftBook()) + JSON.stringify(runInput()));
  const bound = bindRows(head, rows, input);
  return { records: bound.records, errors: [...errors, ...bound.errors] };
}
