// Executed evidence for the keyboard return of the toolbar (`subjects.ts`): the presses of the
// toolbar parts and of the bars, the press and the hover on a menu of the menu bar, the press, the
// key and the cleanup that close a popup, the cleanup of an open menu
// of the menu bar, the cleanup of a dialog, and the reads that open, close and apply the number
// format dialog. A group of its own: its check IDs, workbook and records are its own, so no input
// of another owner changes.
//
// The core checks run on every call, in this process, each in a DOM window of its own: the press
// and the focus listener of a popup (`core-cases.ts`), and `setEditText` of a real editor
// (`edit-text.ts`). The adapter checks run only with `browser`, in bounded child
// processes with their own global DOM (`probe.ts`), one at a time. Without it, they give no
// record. The rows bind and fail closed as the submenu rows do (`../submenu/index.ts`): a drifted
// subject, a missing or another observation, and a fault that changes nothing are errors.

import { createHash } from 'node:crypto';
import { join } from 'node:path';
import type { Inventory, OutcomeEvidence } from '../../action-inventory/index.ts';
import { outcomeCode } from '../save-keys/index.ts';
import { bindRows, type RowSuite, type SubmenuRow } from '../submenu/index.ts';
import type { ProbeSuite } from '../submenu/run.ts';
import { HOSTS } from '../submenu/subjects.ts';
import { focusDrift, subjectOf } from './subjects.ts';

const NAME = 'toolbar-focus';
const sha = (v: string | Uint8Array) => createHash('sha256').update(v).digest('hex');

export const FOCUS_ROWS: RowSuite = { name: NAME, subjectOf, drift: focusDrift };

/** The probe of the group, with the checks that its output may name. */
export const focusProbe = (checks: ProbeSuite['checks']): ProbeSuite => ({
  name: NAME,
  probe: join(import.meta.dir, 'probe.ts'),
  checks,
});

/**
 * Run the toolbar focus checks against the source of `head`. The core checks always run. Only with
 * `browser`, both adapter hosts run theirs in child processes, one at a time.
 */
export async function runChecks(
  head: Inventory,
  browser: boolean
): Promise<{ records: OutcomeEvidence[]; errors: string[] }> {
  // The case modules load only here: an import of this file starts nothing.
  const { focusBook, hostChecks, runInput } = await import('./cases.ts');
  const { runCoreChecks } = await import('./core-cases.ts');
  const rows: SubmenuRow[] = await runCoreChecks();
  const errors: string[] = [];
  if (browser) {
    const { runHost } = await import('../submenu/run.ts');
    for (const host of HOSTS) {
      const run = runHost(host, focusProbe(hostChecks));
      errors.push(...run.errors);
      for (const check of hostChecks(host)) {
        const { [check.check]: actual } = run.observed;
        rows.push({ check, actual, faults: run.faults[check.check] ?? {} });
        if (outcomeCode(run.control[check.check]) !== outcomeCode(check.expected))
          errors.push(`${NAME}: the fault source differs ${check.check}`);
      }
    }
  }
  const input = sha(sha(focusBook()) + JSON.stringify(runInput()));
  const bound = bindRows(head, rows, input, FOCUS_ROWS);
  return { records: bound.records, errors: [...errors, ...bound.errors] };
}
