// Fault controls of the edit facade family of the workbook read owner. Each control runs one fixed
// check against a trusted backend with one genuine defect, and the check must observe another
// outcome than it expects. They live apart from `faults.ts`, which keeps the controls of the first
// families unchanged; `runChecks` runs both lists.
import type { Observation } from '../supervisor/observe.ts';
import { loadedAddedIdentity } from './added-harness.ts';
import { EDIT_CASES, editChecks, REAL_STEPS, type EditSteps } from './edit-checks.ts';

/** The harness identity of this family, taken when the module loads: the code that runs. */
export const EDIT_FAULTS_IDENTITY = loadedAddedIdentity('edit-faults');

export interface EditFaultResult {
  /** The constant name of the control. */
  readonly control: string;
  /** True when the check observed another outcome than it expects. */
  readonly detected: boolean;
}

const pick = (suffix: string) => {
  const found = EDIT_CASES.filter((k) => k.check.endsWith(suffix));
  if (found.length !== 1) throw new Error('fault control names no single check');
  return found;
};

const detected = (o: readonly Observation[]) => o.length === 1 && o[0]!.actual !== o[0]!.expected;

const CONTROLS: readonly (readonly [string, string, EditSteps])[] = [
  // A backend that never forgets an owner: the second document of the tenant is refused.
  ['edit-owner-kept', '.owner.active.forgot', { ...REAL_STEPS, forgets: false }],
  // A backend that gives no valid writer generation: the open is refused at publication.
  ['edit-generation-malformed', '.factory.active.bound', { ...REAL_STEPS, generation: 'g' }],
  // A backend that never reports a release: the facade closes a released session again.
  [
    'edit-release-unreported',
    '.release.active.released-close',
    { ...REAL_STEPS, reportsRelease: false },
  ],
];

/** Runs every control. Every edit facade check runs on the `server` adapter. */
export async function editFaultControls(): Promise<EditFaultResult[]> {
  const out: EditFaultResult[] = [];
  for (const [control, suffix, steps] of CONTROLS)
    out.push({ control, detected: detected(await editChecks(steps, pick(suffix))) });
  return out;
}
