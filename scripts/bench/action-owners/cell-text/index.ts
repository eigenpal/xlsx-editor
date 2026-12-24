// Executed evidence for the cell text changes (`subjects.ts`): the stored value and the string
// item of a cell (`cellValue` and `cellStringItem`), the number format dialog of each adapter,
// whose preview reads the active cell, and `CellEditor.dispose`. This owner is its own group: its
// check IDs, workbooks and records are its own, so no input of another owner changes.
//
// The core checks run on every call, in this process (`core-checks.ts`). The dialog and cell
// editor checks are adapter checks: they run only with `browser`, one bounded child process per
// adapter host with its own global DOM (`probe.ts`). Without it, they give no record, as the
// runner compares adapter records only on a browser run.
//
// It fails closed:
// - A subject that the inventory lacks, or holds as another kind or with other adapters or
//   states, gets no record.
// - A record proves a path only when its observation equals the expected one, which `cases.ts`
//   fixes before the run. A missing observation is the outcome `missing`.
// - Each subject needs, for each required adapter and state that ran, a verified record and two
//   checks with different expected outcomes.
// - Each harness fault must change the outcome of each of its checks (`FAULT_BODIES`). A fault
//   run with no observation detects nothing.
// Records and errors hold only check IDs, constant labels, inventory IDs and digests.

import { isDeepStrictEqual } from 'node:util';
import { createHash } from 'node:crypto';
import {
  EVIDENCE_SCHEMA,
  parseEvidence,
  subjectsOf,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import type { ProbeFault, TextCheck } from './cases.ts';
import { SUBJECT_BY_KEY, TEXT_SUBJECTS, subjectDrift } from './subjects.ts';

export { TEXT_SUBJECTS } from './subjects.ts';

const sha = (v: string | Uint8Array) => createHash('sha256').update(v).digest('hex');

/** The outcome code of an observation: `missing` when the check observed nothing. */
export const outcomeCode = (value: unknown): string =>
  value === undefined || value === null
    ? 'missing'
    : 'v-' + sha(JSON.stringify(value)).slice(0, 40);

/** Detect only a fixed, distinct control outcome, including every nested field. */
export const detected = (observed: unknown, expected: unknown, control: unknown): boolean =>
  control != null && !isDeepStrictEqual(control, expected) && isDeepStrictEqual(observed, control);

/** One executed check, with what it observed and the bytes it ran on. */
export interface TextRow {
  readonly check: TextCheck;
  readonly actual: unknown;
  readonly input: Uint8Array;
}

/** The faults that each check of `checks` did not detect, as error lines. */
export function undetected(
  checks: readonly TextCheck[],
  faults: Readonly<Record<ProbeFault, Readonly<Record<string, unknown>>>>,
  bodies: Readonly<Record<ProbeFault, readonly string[]>>
): string[] {
  const errors: string[] = [];
  for (const check of checks)
    for (const fault of Object.keys(bodies) as ProbeFault[])
      if (
        bodies[fault].includes(check.body) &&
        !detected(faults[fault][check.check], check.expected, check.controls[fault])
      )
        errors.push(`cell-text: undetected ${fault} fault ${check.check}`);
  return errors;
}

/**
 * Bind executed rows to `head`. `ran` names the runtimes whose checks ran: the requirements of
 * each subject apply to those only. Exported for the tests.
 */
export function bindRows(
  head: Inventory,
  rows: readonly TextRow[],
  ran: readonly TextCheck['runtime'][]
): { records: OutcomeEvidence[]; errors: string[] } {
  const { errors, keys: drifted } = subjectDrift(head);
  const subjects = subjectsOf(head);
  const records: OutcomeEvidence[] = [];
  const seen = new Set<string>();
  for (const { check, actual, input } of rows) {
    const expected = outcomeCode(check.expected);
    const observed = outcomeCode(actual);
    if (observed !== expected) errors.push('cell-text: unverified ' + check.check);
    const declared = SUBJECT_BY_KEY.get(check.subject);
    const subject = declared && subjects.get(declared.id);
    if (!declared || !subject || drifted.has(check.subject)) continue;
    if (
      !(declared.adapters as readonly string[]).includes(check.runtime) ||
      !declared.states.includes(check.state)
    ) {
      errors.push('cell-text: not required ' + check.check);
      continue;
    }
    if (seen.has(check.check)) {
      errors.push('cell-text: duplicate record ' + check.check);
      continue;
    }
    seen.add(check.check);
    records.push({
      subject: { kind: subject.kind, id: declared.id },
      fingerprint: subject.fingerprint,
      check: check.check,
      adapter: check.runtime,
      state: check.state,
      inputDigest: sha(
        JSON.stringify([
          check.check,
          check.runtime,
          check.state,
          check.body,
          check.args,
          sha(input),
        ])
      ),
      expected,
      actual: observed,
    });
  }
  for (const s of TEXT_SUBJECTS) {
    if (drifted.has(s.key)) continue;
    for (const adapter of s.adapters) {
      if (!(ran as readonly string[]).includes(adapter)) continue;
      for (const state of s.states) {
        const mine = records.filter(
          (r) => r.subject.id === s.id && r.adapter === adapter && r.state === state
        );
        if (!mine.some((r) => r.actual === r.expected))
          errors.push(`cell-text: missing ${s.key} ${adapter}/${state}`);
        if (new Set(mine.map((r) => r.expected)).size < 2)
          errors.push(`cell-text: no other outcome for ${s.key} ${adapter}/${state}`);
      }
    }
  }
  const parsed = parseEvidence({ schema: EVIDENCE_SCHEMA, records });
  if (!parsed.ok)
    return { records: [], errors: errors.concat(parsed.errors.map((e) => `cell-text: ${e}`)) };
  return { records: parsed.records, errors };
}

/**
 * Run the cell text checks against the source of `head`. The core checks always run. Only with
 * `browser`, the React and the Vue host each run their page checks in a child process.
 */
export async function runChecks(
  head: Inventory,
  browser: boolean
): Promise<{ records: OutcomeEvidence[]; errors: string[] }> {
  // The case modules load only here: an import of this file starts nothing.
  const cases = await import('./cases.ts');
  const { runCoreChecks } = await import('./core-checks.ts');
  const first = cases.textBook();
  const replaced = new Uint8Array([...first, ...cases.otherBook()]);
  const repeated = new Uint8Array([...first, ...first]);
  const formulas = cases.formulaBook();
  const inputFor = (k: TextCheck) =>
    k.subject === 'content'
      ? formulas
      : k.state === 'inactive'
        ? replaced
        : k.body === 'dispose.disposed.remount'
          ? repeated
          : first;
  const rows: TextRow[] = [];
  const errors: string[] = [];
  const ran: TextCheck['runtime'][] = ['core'];
  const core = runCoreChecks();
  const coreChecks = cases.coreChecks();
  for (const check of coreChecks)
    rows.push({ check, actual: core.observed[check.check], input: inputFor(check) });
  errors.push(...undetected(coreChecks, core.faults, cases.FAULT_BODIES));
  if (browser) {
    for (const host of cases.HOSTS) {
      ran.push(host);
      const run = cases.runProbe(host);
      errors.push(...run.errors);
      const checks = cases.pageChecks(host);
      for (const check of checks)
        rows.push({ check, actual: run.observed[check.check], input: inputFor(check) });
      errors.push(...undetected(checks, run.faults, cases.FAULT_BODIES));
    }
  }
  const bound = bindRows(head, rows, ran);
  return { records: bound.records, errors: [...new Set(errors.concat(bound.errors))] };
}
