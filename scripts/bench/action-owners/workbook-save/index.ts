// Executed action checks of the workbook save owner (server task 2.4): the cached results write of
// core, the touched part check of the save-copy store, the save copy and its result mapping of
// the server, and the disposal of the result ledger. `runChecks` runs a fixed list of small
// in-process checks on synthetic workbooks against the real code, binds each record to the
// fingerprint of the source that ran, and returns parsed evidence. The core subjects always run.
// The two consumer sites of the server run on the `server` adapter, so they run only when the
// caller asks for noncore adapters.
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
import { FIXED_SUBJECTS, subjectProblems } from './subjects.ts';

const ROOT = resolve(import.meta.dir, '../../../..');

/** The server folders whose files a record can name, or whose code the checks run. */
const SCOPE_DIRS = ['packages/server/src/workbook-save', 'packages/server/src/workbook-results'];

/**
 * The core files that a record can name: the cached results write and the document store that
 * holds its touched part check.
 */
const HELPER_FILES = [
  'packages/core/src/store/store/cached-results.ts',
  'packages/core/src/store/store/document-store.ts',
] as const;

export interface CheckResult {
  readonly records: OutcomeEvidence[];
  readonly errors: string[];
}

/** The digest of every source file that a record of this owner can name. */
function sourceDigest(): string {
  return `${readScope(ROOT, SCOPE_DIRS).digest}:${harnessDigest(HELPER_FILES)}`;
}

async function observe(browser: boolean): Promise<{
  observations: Observation[];
  faults: string[];
  loaded: Map<Family, string>;
}> {
  const { writeChecks, WRITE_IDENTITY } = await import('./write-checks.ts');
  const { saveChecks, SAVE_IDENTITY } = await import('./save-checks.ts');
  const { ledgerChecks, LEDGER_IDENTITY } = await import('./ledger-checks.ts');
  const { retryChecks, RETRY_IDENTITY } = await import('./retry-checks.ts');
  const { coordinatorChecks, COORDINATOR_IDENTITY } = await import('./coordinator-checks.ts');
  const { facadeChecks, FACADE_IDENTITY } = await import('./facade-checks.ts');
  const { faultControls, FAULTS_IDENTITY } = await import('./faults.ts');
  const loaded = new Map<Family, string>(
    [
      WRITE_IDENTITY,
      SAVE_IDENTITY,
      LEDGER_IDENTITY,
      RETRY_IDENTITY,
      COORDINATOR_IDENTITY,
      FACADE_IDENTITY,
      FAULTS_IDENTITY,
    ].map((i) => [i.family, i.digest])
  );
  const observations = [
    ...(await writeChecks()),
    ...(browser ? await saveChecks() : []),
    ...(browser ? await retryChecks() : []),
    ...(browser ? await coordinatorChecks() : []),
    ...(browser ? await facadeChecks() : []),
    ...(await ledgerChecks()),
  ];
  const faults = (await faultControls())
    .filter((f) => !f.detected)
    .map((f) => `workbook-save.fault-undetected.${f.control}`);
  return { observations, faults, loaded };
}

/**
 * Runs the workbook save checks against the head inventory. A record names a subject only when
 * the inventory of the working tree on disk, which is the code that runs, gives it the head
 * fingerprint, and only when the source and harness files kept their bytes through the run.
 */
export async function runChecks(head: Inventory, browser: boolean): Promise<CheckResult> {
  const errors: string[] = [];
  for (const p of subjectProblems(head))
    errors.push(`workbook-save.subject-${p.code}${p.index >= 0 ? `.${p.index}` : ''}`);

  let before: string;
  let executed: Map<string, string>;
  try {
    before = sourceDigest();
    executed = new Map(
      [...subjectsOf(buildInventory(workingTree(ROOT)))].map(([id, s]) => [id, s.fingerprint])
    );
  } catch {
    return { records: [], errors: [...errors, 'workbook-save.source-unreadable'] };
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
      errors.push(`workbook-save.source-drift.${index}`);
      return;
    }
    bound.set(fixed.id, { kind: s.kind, fingerprint: s.fingerprint });
  });

  const harnessBefore = currentDigests();
  const { observations, faults, loaded } = await observe(browser);
  errors.push(...faults);
  const harnessChanged = changedFamilies(loaded, harnessBefore, currentDigests());
  if (harnessChanged.length > 0)
    return {
      records: [],
      errors: [...errors, ...harnessChanged.map((f) => `workbook-save.harness-changed.${f}`)],
    };
  let after: string | undefined;
  try {
    after = sourceDigest();
  } catch {
    after = undefined;
  }
  if (after !== before) return { records: [], errors: [...errors, 'workbook-save.source-changed'] };

  const records: OutcomeEvidence[] = [];
  for (const o of observations) {
    if (o.actual === 'error' || o.actual === 'timeout')
      errors.push(`workbook-save.check-${o.actual}.${o.check}`);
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

  // Every required adapter and state of a bound subject needs a positive observation, and every
  // subject that ran needs a control with another expected outcome. A subject that no input can
  // reach has neither, and fails here.
  FIXED_SUBJECTS.forEach((fixed, index) => {
    if (!bound.has(fixed.id)) return;
    const mine = observations.filter((o) => o.id === fixed.id);
    for (const adapter of fixed.adapters) {
      if (adapter !== 'core' && !browser) continue;
      for (const state of fixed.states)
        if (!mine.some((o) => o.role === 'positive' && o.adapter === adapter && o.state === state))
          errors.push(`workbook-save.state-missing.${index}.${adapter}.${state}`);
      const positive = new Set(mine.filter((o) => o.role === 'positive').map((o) => o.expected));
      if (
        !mine.some(
          (o) => o.role === 'control' && o.adapter === adapter && !positive.has(o.expected)
        )
      )
        errors.push(`workbook-save.control-missing.${index}.${adapter}`);
    }
  });

  const parsed = parseEvidence({ schema: 1, records });
  if (!parsed.ok) return { records: [], errors: [...errors, ...parsed.errors] };
  return { records: parsed.records, errors };
}
