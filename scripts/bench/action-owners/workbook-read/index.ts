// Executed action checks of the workbook read owner: the new consumer and reflective-call sites of
// `packages/server/src/workbook-access`, `workbook-source` and `workbook`, and the activation
// listener and the host gate calls of `WorkbookSupervisor` (server task 2.2;
// workbook-action-performance tasks 1.2 and 1.3), and the same upload and backend calls through
// the edit facade (server task 2.3, `edit-checks.ts`). `runChecks` runs a fixed list of small checks
// on committed generated fixtures against the real code, binds each record to the fingerprint of
// the source that ran, and returns parsed evidence. Every subject of this owner runs on the
// `server` adapter, so the checks run only when the caller asks for noncore adapters.
//
// Errors are constant codes, with a case index or a check ID at most. They never hold a path, an
// identifier from a run, a value or a message from a thrown error.
import { resolve } from 'node:path';
import {
  buildInventory,
  parseEvidence,
  subjectsOf,
  workingTree,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import type { Observation } from '../supervisor/observe.ts';
import { harnessDigest } from '../supervisor/harness.ts';
import { readScope } from '../supervisor/source.ts';
import { changedFamilies, currentDigests, type Family } from './harness.ts';
import { withoutSavePath } from '../workbook-save/subjects.ts';
import { SCOPE_DIRS } from './subjects.ts';
import {
  FIXED_SUBJECTS,
  subjectProblems,
  revisionChecks,
  loadedUpdateDigest,
  updateDigest,
} from './revision-checks.ts';
import { changedAddedFamilies, currentAddedDigests, type AddedFamily } from './added-harness.ts';

const ROOT = resolve(import.meta.dir, '../../../..');

/**
 * The files outside the scope that a record can name or that the checks run: the core helpers
 * that the inventory follows from a site to its reader, the supervisor files that declare the
 * activation listener and the host gate calls, and the counted package read of the open.
 */
const HELPER_FILES = [
  'packages/core/src/cascade/values.ts',
  'packages/core/src/store/pivot/pivot-preview.ts',
  'packages/core/src/store/package/package.ts',
  'packages/server/src/supervisor/workbook-sessions.ts',
  'packages/server/src/supervisor/wiring.ts',
] as const;

export interface CheckResult {
  readonly records: OutcomeEvidence[];
  readonly errors: string[];
}

/** The digest of every source file that a record of this owner can name. */
function sourceDigest(): string {
  return `${readScope(ROOT, SCOPE_DIRS).digest}:${harnessDigest(HELPER_FILES)}`;
}

/**
 * Runs every fault control of this owner: the controls of the first families, then those of the
 * edit facade. `runChecks` reports each control that did not detect its defect.
 */
export async function faultRuns(): Promise<
  { readonly control: string; readonly detected: boolean }[]
> {
  const { faultControls } = await import('./faults.ts');
  const { editFaultControls } = await import('./edit-faults.ts');
  return [...(await faultControls()), ...(await editFaultControls())];
}

async function observe(): Promise<{
  observations: Observation[];
  faults: string[];
  loaded: Map<Family, string>;
  loadedAdded: Map<AddedFamily, string>;
}> {
  const { sourceChecks, SOURCE_IDENTITY } = await import('./source-checks.ts');
  const { readChecks, READ_IDENTITY } = await import('./read-checks.ts');
  const { uploadChecks, UPLOAD_IDENTITY } = await import('./upload-checks.ts');
  const { FAULTS_IDENTITY } = await import('./faults.ts');
  const { editChecks, EDIT_IDENTITY } = await import('./edit-checks.ts');
  const { EDIT_FAULTS_IDENTITY } = await import('./edit-faults.ts');
  const loaded = new Map<Family, string>(
    [SOURCE_IDENTITY, READ_IDENTITY, UPLOAD_IDENTITY, FAULTS_IDENTITY].map((i) => [
      i.family,
      i.digest,
    ])
  );
  const loadedAdded = new Map<AddedFamily, string>(
    [EDIT_IDENTITY, EDIT_FAULTS_IDENTITY].map((i) => [i.family, i.digest])
  );
  const observations = [
    ...(await sourceChecks()),
    ...(await revisionChecks()),
    ...(await readChecks()),
    ...(await uploadChecks()),
    ...(await editChecks()),
  ];
  const faults = (await faultRuns())
    .filter((f) => !f.detected)
    .map((f) => `workbook-read.fault-undetected.${f.control}`);
  return { observations, faults, loaded, loadedAdded };
}

/**
 * Runs the workbook read checks against the head inventory. A record names a subject only when
 * the inventory of the working tree on disk, which is the code that runs, gives it the head
 * fingerprint, and only when the source and harness files kept their bytes through the run.
 */
export async function runChecks(head: Inventory, browser: boolean): Promise<CheckResult> {
  const errors: string[] = [];
  // The abort listeners of a supervised save belong to the workbook save owner.
  for (const p of subjectProblems(withoutSavePath(head)))
    errors.push(`workbook-read.subject-${p.code}${p.index >= 0 ? `.${p.index}` : ''}`);
  if (!browser) return { records: [], errors };

  let before: string;
  let executed: Map<string, string>;
  try {
    before = sourceDigest();
    executed = new Map(
      [...subjectsOf(buildInventory(workingTree(ROOT)))].map(([id, s]) => [id, s.fingerprint])
    );
  } catch {
    return { records: [], errors: [...errors, 'workbook-read.source-unreadable'] };
  }
  const subjects = subjectsOf(head);
  const bound = new Map<
    string,
    { kind: OutcomeEvidence['subject']['kind']; fingerprint: string }
  >();
  FIXED_SUBJECTS.forEach((fixed, index) => {
    const s = subjects.get(fixed.id);
    if (!s) return;
    if (executed.get(fixed.id) !== s.fingerprint) {
      errors.push(`workbook-read.source-drift.${index}`);
      return;
    }
    bound.set(fixed.id, { kind: s.kind, fingerprint: s.fingerprint });
  });

  const beforeUpdates = updateDigest();
  const harnessBefore = currentDigests();
  const addedBefore = currentAddedDigests();
  const { observations, faults, loaded, loadedAdded } = await observe();
  errors.push(...faults);
  const harnessChanged = [
    ...changedFamilies(loaded, harnessBefore, currentDigests()),
    ...changedAddedFamilies(loadedAdded, addedBefore, currentAddedDigests()),
  ];
  if (loadedUpdateDigest !== beforeUpdates || beforeUpdates !== updateDigest())
    return { records: [], errors: [...errors, 'workbook-read.harness-changed.revision'] };
  if (harnessChanged.length > 0)
    return {
      records: [],
      errors: [...errors, ...harnessChanged.map((f) => `workbook-read.harness-changed.${f}`)],
    };
  let after: string | undefined;
  try {
    after = sourceDigest();
  } catch {
    after = undefined;
  }
  if (after !== before) return { records: [], errors: [...errors, 'workbook-read.source-changed'] };

  const records: OutcomeEvidence[] = [];
  for (const o of observations) {
    if (o.actual === 'error' || o.actual === 'timeout')
      errors.push(`workbook-read.check-${o.actual}.${o.check}`);
    const subject = bound.get(o.id);
    if (!subject) continue;
    records.push({
      subject: { kind: subject.kind, id: o.id },
      fingerprint: subject.fingerprint,
      check: o.check,
      adapter: o.adapter,
      state: o.state,
      inputDigest: o.inputDigest,
      expected: o.expected,
      actual: o.actual,
    });
  }

  // Every required state of a bound subject needs a positive observation, and every subject
  // that ran needs a control with another expected outcome. A subject that no input can reach
  // has neither, and fails here.
  FIXED_SUBJECTS.forEach((fixed, index) => {
    if (!bound.has(fixed.id)) return;
    const mine = observations.filter((o) => o.id === fixed.id);
    for (const state of fixed.states)
      if (!mine.some((o) => o.role === 'positive' && o.state === state))
        errors.push(`workbook-read.state-missing.${index}.${state}`);
    const positive = new Set(mine.filter((o) => o.role === 'positive').map((o) => o.expected));
    if (!mine.some((o) => o.role === 'control' && !positive.has(o.expected)))
      errors.push(`workbook-read.control-missing.${index}`);
  });

  const parsed = parseEvidence({ schema: 1, records });
  if (!parsed.ok) return { records: [], errors: [...errors, ...parsed.errors] };
  return { records: parsed.records, errors };
}
