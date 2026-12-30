// The checks press the box beside the formula text in both adapters. They also verify
// pointer release, the document listener and its removal when the adapter handles them.
// All subjects belong to adapters. The checks run the probes only with `browser`.
// With it, each host runs in a bounded child process.
// Without it, the checks inspect only the subject list. The child processes use their
// own DOM (`probe.ts`) and a model of the field layout (`page.ts`).
//
// It fails closed:
// - A subject that the inventory lacks, or holds with another source, adapters or states, gets
//   no record.
// - A record proves a subject only when its observation equals the expected one, which `cases.ts`
//   fixes before the run. A missing observation is the outcome `missing`.
// - Each fixed check gives a record. No check is left out.
// - Each harness fault must change the outcome of the checks that name it. A fault run with no
//   observation detects nothing.
// Records and errors hold only check IDs, constant labels, inventory IDs and digests.

import { createHash } from 'node:crypto';
import {
  parseEvidence,
  subjectsOf,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import { detected, outcomeCode } from '../save-keys/index.ts';
import type { FieldCaretCheck, ProbeRun } from './cases.ts';
import { subjectDrift, type Host } from './subjects.ts';

const sha = (v: string | Uint8Array) => createHash('sha256').update(v).digest('hex');

/** The digest of what a run depends on beside the source: the workbook and the fixed sizes. */
export const inputOf = (book: Uint8Array, input: object): string =>
  sha(sha(book) + JSON.stringify(input));

/** Bind the probe runs of the hosts to `head`. Exported for the tests. */
export function bindRuns(
  head: Inventory,
  checks: readonly FieldCaretCheck[],
  runs: Readonly<Record<Host, ProbeRun>>,
  input: string
): { records: OutcomeEvidence[]; errors: string[] } {
  const { errors, ids: drifted } = subjectDrift(head);
  const subjects = subjectsOf(head);
  const records: OutcomeEvidence[] = [];
  for (const { check, host, subject: id, state, expected, faults } of checks) {
    const run = runs[host];
    const actual = outcomeCode(run.observed[check]);
    if (actual !== outcomeCode(expected)) errors.push('field-caret: unverified ' + check);
    for (const fault of faults)
      if (!detected(run.controls[fault][check], expected))
        errors.push(`field-caret: undetected ${fault} ${check}`);
    const subject = subjects.get(id);
    if (drifted.has(id) || !subject) continue;
    records.push({
      subject: { kind: subject.kind, id },
      fingerprint: subject.fingerprint,
      check,
      adapter: host,
      state,
      inputDigest: sha(JSON.stringify([check, host, state, input])),
      expected: outcomeCode(expected),
      actual,
    });
  }
  errors.unshift(...runs.react.errors, ...runs.vue.errors);
  const parsed = parseEvidence({ schema: 1, records });
  if (!parsed.ok) return { records: [], errors: errors.concat(parsed.errors) };
  return { records: parsed.records, errors };
}

/**
 * Check the field caret against the given source. With `browser`, each adapter runs
 * in its own child process. Without it, check only the subject list.
 */
export async function runChecks(
  head: Inventory,
  browser: boolean
): Promise<{ records: OutcomeEvidence[]; errors: string[] }> {
  if (!browser) return { records: [], errors: subjectDrift(head).errors };
  // The probe modules load only here: an import of this file starts nothing.
  const { caretBook, fieldCaretChecks, runInput, runProbe } = await import('./cases.ts');
  const runs = { react: runProbe('react'), vue: runProbe('vue') };
  return bindRuns(head, fieldCaretChecks(), runs, inputOf(caretBook(), runInput()));
}
