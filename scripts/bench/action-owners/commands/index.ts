// The executed checks of the command fixes for the action inventory (workbook-action-performance,
// tasks 1.2 and 1.3, and its diagnostic contract): each editor command runs inside one command
// boundary, and a delayed command keeps the state of its press (`subjects.ts`). The core cases
// (`core-cases.ts`) run on every call. The adapter cases run in a real browser only when `browser`
// is true: the save key and `execute` of `useEditorCommand` (`cases.ts`), and the routes of the
// menu bar, the context menu, the toolbar, the cell editor and the grid (`route-cases.ts`).
//
// It returns inventory evidence bound to the head inventory: each record names its subject's
// current fingerprint, and the digest of the generated input that the case ran. A subject that
// the head inventory lacks or changed in shape gives an error and no record. A subject whose
// required adapter and state pairs the records do not all verify gives an error too, so a
// missing or failed case never passes. `parseEvidence` checks the records before they leave.

import {
  EVIDENCE_SCHEMA,
  parseEvidence,
  subjectsOf,
  verify,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import { bindRecords, type CaseSpec, type Observation } from './evidence.ts';
import { CORE_CASES } from './core-cases.ts';
import { runCases } from './core-rig.ts';
import { S, isCore, type SubjectKey } from './subjects.ts';

export { COMMAND_SUBJECTS } from './subjects.ts';

type Run = { spec: CaseSpec; seen: Observation | null };

/** Bind runs to `head`, and require each subject that ran to be verified. */
export function evidenceOf(
  head: Inventory,
  runs: readonly Run[],
  browser: boolean
): { records: OutcomeEvidence[]; errors: string[] } {
  const bound = bindRecords(head, runs);
  const errors = [...bound.errors];
  const subjects = subjectsOf(head);
  for (const [key, declared] of Object.entries(S) as [SubjectKey, (typeof S)[SubjectKey]][]) {
    if (!isCore(declared) && !browser) continue;
    const current = subjects.get(declared.id);
    if (!current) continue; // `bindRecords` named the missing subject.
    const own = bound.records.filter((r) => r.subject.id === declared.id);
    if (verify(current, own).state !== 'verified')
      errors.push(`commands: subject ${key} unverified`);
  }
  const parsed = parseEvidence({ schema: EVIDENCE_SCHEMA, records: bound.records });
  if (!parsed.ok)
    return { records: [], errors: [...errors, ...parsed.errors.map((e) => `commands: ${e}`)] };
  return { records: parsed.records, errors };
}

/**
 * Run the command checks against `head`. Core cases always run; the adapter cases run in a
 * headless browser only when `browser` is true.
 */
export async function runChecks(
  head: Inventory,
  browser: boolean
): Promise<{ records: OutcomeEvidence[]; errors: string[] }> {
  const runs: Run[] = await runCases(CORE_CASES);
  const errors: string[] = [];
  if (browser) {
    const { runCommandCases } = await import('./browser-checks.ts');
    const page = await runCommandCases();
    runs.push(...page.runs);
    errors.push(...page.errors);
  }
  const out = evidenceOf(head, runs, browser);
  return { records: out.records, errors: [...errors, ...out.errors] };
}
