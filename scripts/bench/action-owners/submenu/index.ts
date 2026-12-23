// Executed evidence for the submenus of the menu bar (`subjects.ts`): the hover, press and key
// handlers of a submenu row, the stop of the placement of its panel, and the listeners of that
// placement. A group of its own: its check IDs, workbook and records are its own, so no input of
// another owner changes.
//
// The core checks run on every call, in this process, in a DOM window of their own
// (`core-cases.ts`). The adapter checks run only with `browser`, in bounded child processes with
// their own global DOM (`probe.ts`). Without it, they give no record. A DOM without layout has no
// gap between a row and its panel and no real touch: `scripts/verify-demo-submenus.ts` checks
// those in a browser.
//
// It fails closed:
// - A subject that the inventory lacks, or holds with other adapters or states, gets no record.
// - A record proves a subject only when its observation equals the expected one, which `cases.ts`
//   fixes before the run. A missing observation is the outcome `missing`.
// - Each fault of a check must change its outcome. A fault run with no observation detects
//   nothing, and the sources with every fault off must give the expected outcome too.
// Records and errors hold only check IDs, constant labels, inventory IDs and digests.

import { createHash } from 'node:crypto';
import {
  parseEvidence,
  subjectsOf,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import { detected, outcomeCode } from '../save-keys/index.ts';
import type { SubmenuCheck } from './cases.ts';
import { HOSTS, subjectDrift, subjectOf, type SubmenuSubject } from './subjects.ts';

const sha = (v: string | Uint8Array) => createHash('sha256').update(v).digest('hex');

/** One executed check: what it observed, and what each of its faults gave. */
export interface SubmenuRow {
  readonly check: SubmenuCheck<string>;
  readonly actual: unknown;
  readonly faults: Readonly<Record<string, unknown>>;
}

/** The name and the subjects of a group whose rows `bindRows` binds. */
export interface RowSuite {
  readonly name: string;
  subjectOf(runtime: SubmenuCheck['runtime'], key: string): SubmenuSubject | undefined;
  drift(head: Inventory): { errors: string[]; ids: Set<string> };
}
const SUBMENU: RowSuite = { name: 'submenu', subjectOf, drift: (head) => subjectDrift(head) };

/** Bind executed rows to `head`. Exported for the tests and for a group with its own `suite`. */
export function bindRows(
  head: Inventory,
  rows: readonly SubmenuRow[],
  input: string,
  suite = SUBMENU
): { records: OutcomeEvidence[]; errors: string[] } {
  const { errors, ids: drifted } = suite.drift(head);
  const subjects = subjectsOf(head);
  const records: OutcomeEvidence[] = [];
  for (const { check: k, actual, faults } of rows) {
    const expected = outcomeCode(k.expected);
    const observed = outcomeCode(actual);
    if (observed !== expected) errors.push(`${suite.name}: unverified ${k.check}`);
    for (const fault of k.faults)
      if (!detected(faults[fault], k.expected))
        errors.push(`${suite.name}: undetected ${fault} ${k.check}`);
    const declared = suite.subjectOf(k.runtime, k.subject);
    if (!declared?.states.includes(k.state)) {
      errors.push(`${suite.name}: not required ${k.check}`);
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
      inputDigest: sha(JSON.stringify([k.check, k.runtime, k.state, k.body, k.arg ?? '', input])),
      expected,
      actual: observed,
    });
  }
  const parsed = parseEvidence({ schema: 1, records });
  if (!parsed.ok) return { records: [], errors: errors.concat(parsed.errors) };
  return { records: parsed.records, errors };
}

/**
 * Run the submenu checks against the source of `head`. The core checks always run. Only with
 * `browser`, both adapter hosts run theirs in child processes, one at a time.
 */
export async function runChecks(
  head: Inventory,
  browser: boolean
): Promise<{ records: OutcomeEvidence[]; errors: string[] }> {
  // The case modules load only here: an import of this file starts nothing.
  const { hostChecks, runInput, submenuBook } = await import('./cases.ts');
  const { runCoreChecks } = await import('./core-cases.ts');
  const rows: SubmenuRow[] = [...(await runCoreChecks())];
  const errors: string[] = [];
  if (browser) {
    const { runHost } = await import('./run.ts');
    for (const host of HOSTS) {
      const run = runHost(host);
      errors.push(...run.errors);
      for (const check of hostChecks(host)) {
        const { [check.check]: actual } = run.observed;
        rows.push({ check, actual, faults: run.faults[check.check] ?? {} });
        if (outcomeCode(run.control[check.check]) !== outcomeCode(check.expected))
          errors.push('submenu: the fault source differs ' + check.check);
      }
    }
  }
  const input = sha(sha(submenuBook()) + JSON.stringify(runInput()));
  const bound = bindRows(head, rows, input);
  return { records: bound.records, errors: [...errors, ...bound.errors] };
}
