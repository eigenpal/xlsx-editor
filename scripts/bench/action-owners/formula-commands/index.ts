// Executed evidence for the commands that act while a formula edit is open (`subjects.ts`): the
// reads of a toolbar slot, `focus` of the editor instance, Undo and Redo of the Edit menu, and the
// double-click and the right press on a sheet tab. A group of its own: its check IDs, workbook and
// records are its own, so no input of another owner changes.
//
// Every check runs in a bounded child process with its own global DOM (`probe.ts`), and none opens
// a port. The core checks run on every call. The adapter checks run only with `browser`, one host
// at a time. Without it, they give no record. A DOM without layout has no undo list of the page:
// only a browser shows how its own undo of typed text mixes with these steps.
//
// The rows bind and fail closed as the submenu rows do (`../submenu/index.ts`): a drifted subject,
// a missing or another observation, and a fault that changes nothing are errors.

import { createHash } from 'node:crypto';
import { join } from 'node:path';
import type { Inventory, OutcomeEvidence } from '../../action-inventory/index.ts';
import { outcomeCode } from '../save-keys/index.ts';
import { bindRows, type RowSuite, type SubmenuRow } from '../submenu/index.ts';
import type { ProbeSuite } from '../submenu/run.ts';
import type { Host, Runtime } from '../submenu/subjects.ts';
import { formulaDrift, RUNTIMES, subjectOf } from './subjects.ts';

const NAME = 'formula-commands';
const sha = (v: string | Uint8Array) => createHash('sha256').update(v).digest('hex');

export const FORMULA_ROWS: RowSuite = { name: NAME, subjectOf, drift: formulaDrift };

/** The probe of one runtime, with the checks that its output may name. */
export const formulaProbe = (checks: ProbeSuite['checks']): ProbeSuite => ({
  name: NAME,
  probe: join(import.meta.dir, 'probe.ts'),
  checks,
});

/**
 * Run the formula command checks against the source of `head`. The core checks always run, and the
 * checks of both adapter hosts only with `browser`.
 */
export async function runChecks(
  head: Inventory,
  browser: boolean
): Promise<{ records: OutcomeEvidence[]; errors: string[] }> {
  // The case modules load only here: an import of this file starts nothing.
  const { checksOf, formulaBook, runInput } = await import('./cases.ts');
  const { runHost } = await import('../submenu/run.ts');
  const rows: SubmenuRow[] = [];
  const errors: string[] = [];
  const runtimes: readonly Runtime[] = browser ? RUNTIMES : ['core'];
  for (const runtime of runtimes) {
    const checks = checksOf(runtime);
    // The runner gives the name to the probe and expects it back. This probe knows `core` too.
    const run = runHost(
      runtime as Host,
      formulaProbe(() => checks)
    );
    errors.push(...run.errors);
    for (const check of checks) {
      const { [check.check]: actual } = run.observed;
      rows.push({ check, actual, faults: run.faults[check.check] ?? {} });
      if (outcomeCode(run.control[check.check]) !== outcomeCode(check.expected))
        errors.push(`${NAME}: the fault source differs ${check.check}`);
    }
  }
  const input = sha(sha(formulaBook()) + JSON.stringify(runInput()));
  const bound = bindRows(head, rows, input, FORMULA_ROWS);
  return { records: bound.records, errors: [...errors, ...bound.errors] };
}
