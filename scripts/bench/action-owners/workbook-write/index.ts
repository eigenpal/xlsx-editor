// Executed action checks of the workbook write owner: the routes and consumer sites of
// `packages/server/src/workbook-writer`, `workbook-command` and `workbook-wire` (server task 2.3).
// `runChecks` runs a fixed list of small in-process checks on synthetic workbooks against the real
// code, binds each record to the fingerprint of the source that ran, and returns parsed evidence.
// The two routes run on the `core` adapter and always run. The two consumer sites run on the
// `server` adapter, so they run only when the caller asks for noncore adapters.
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
import { FIXED_SUBJECTS, SCOPE_DIRS, subjectProblems } from './subjects.ts';

import {
  RESULTS,
  calculationChecks,
  calculationFaults,
  calculationDigest,
  sameHarness,
} from './calculation-checks.ts';
const ROOT = resolve(import.meta.dir, '../../../..');

/**
 * The files outside the scope that the checks run and that a record can name: the snapshot
 * capture and the bounded package read of the writer, and the journal and the replay body that
 * the handler checks drive.
 */
const HELPER_FILES = [
  'packages/server/src/workbook-source/snapshot.ts',
  'packages/server/src/supervisor/replay-body.ts',
  'packages/server/src/journal/index.ts',
] as const;

export interface CheckResult {
  readonly records: OutcomeEvidence[];
  readonly errors: string[];
}

/** The digest of every source file that a record of this owner can name. */
function sourceDigest(): string {
  return `${readScope(ROOT, [...SCOPE_DIRS, 'packages/server/src/workbook-calculation', 'packages/server/src/workbook-results']).digest}:${calculationDigest()}:${harnessDigest(HELPER_FILES)}`;
}

async function observe(browser: boolean): Promise<{
  observations: Observation[];
  faults: string[];
  loaded: Map<Family, string>;
}> {
  const { windowChecks, WINDOW_IDENTITY } = await import('./window-checks.ts');
  const { writerChecks, WRITER_IDENTITY } = await import('./writer-checks.ts');
  const { faultControls, FAULTS_IDENTITY } = await import('./faults.ts');
  const loaded = new Map<Family, string>(
    [WINDOW_IDENTITY, WRITER_IDENTITY, FAULTS_IDENTITY].map((i) => [i.family, i.digest])
  );
  const observations = [
    ...(await windowChecks()),
    ...(await calculationChecks(browser)),
    ...(await writerChecks()).filter((o) => browser || o.adapter === 'core'),
  ];
  const faults = [...(await faultControls()), ...(await calculationFaults())]
    .filter((f) => !f.detected)
    .map((f) => `workbook-write.fault-undetected.${f.control}`);
  return { observations, faults, loaded };
}

/**
 * Runs the workbook write checks against the head inventory. A record names a subject only when
 * the inventory of the working tree on disk, which is the code that runs, gives it the head
 * fingerprint, and only when the source and harness files kept their bytes through the run.
 */
export async function runChecks(head: Inventory, browser: boolean): Promise<CheckResult> {
  const errors: string[] = [];
  for (const p of subjectProblems(head))
    errors.push(`workbook-write.subject-${p.code}${p.index >= 0 ? `.${p.index}` : ''}`);

  let before: string;
  let executed: Map<string, string>;
  try {
    before = sourceDigest();
    executed = new Map(
      [...subjectsOf(buildInventory(workingTree(ROOT)))].map(([id, s]) => [id, s.fingerprint])
    );
  } catch {
    return { records: [], errors: [...errors, 'workbook-write.source-unreadable'] };
  }
  const subjects = subjectsOf(head);
  const bound = new Map<
    string,
    { kind: OutcomeEvidence['subject']['kind']; fingerprint: string }
  >();
  [...FIXED_SUBJECTS, ...RESULTS].forEach((fixed, index) => {
    const s = subjects.get(fixed.id);
    if (
      !s ||
      s.kind !== fixed.kind ||
      [...s.states].sort().join() !== [...fixed.states].sort().join() ||
      [...s.adapters].sort().join() !== [...fixed.adapters].sort().join()
    ) {
      errors.push('workbook-write.subject-invalid.' + index);
      return;
    }
    if (executed.get(fixed.id) !== s.fingerprint) {
      errors.push(`workbook-write.source-drift.${index}`);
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
      errors: [...errors, ...harnessChanged.map((f) => `workbook-write.harness-changed.${f}`)],
    };
  let after: string | undefined;
  try {
    after = sourceDigest();
  } catch {
    after = undefined;
  }
  if (after !== before || !sameHarness())
    return { records: [], errors: [...errors, 'workbook-write.source-changed'] };

  const records: OutcomeEvidence[] = [];
  for (const o of observations) {
    if (o.actual === 'error' || o.actual === 'timeout')
      errors.push(`workbook-write.check-${o.actual}.${o.check}`);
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
  [...FIXED_SUBJECTS, ...RESULTS].forEach((fixed, index) => {
    if (!bound.has(fixed.id)) return;
    const mine = observations.filter((o) => o.id === fixed.id);
    for (const adapter of fixed.adapters) {
      if (adapter !== 'core' && !browser) continue;
      for (const state of fixed.states)
        if (!mine.some((o) => o.role === 'positive' && o.adapter === adapter && o.state === state))
          errors.push(`workbook-write.state-missing.${index}.${adapter}.${state}`);
      const positive = new Set(mine.filter((o) => o.role === 'positive').map((o) => o.expected));
      if (
        !mine.some(
          (o) => o.role === 'control' && o.adapter === adapter && !positive.has(o.expected)
        )
      )
        errors.push(`workbook-write.control-missing.${index}.${adapter}`);
    }
  });

  const parsed = parseEvidence({ schema: 1, records });
  if (!parsed.ok) return { records: [], errors: [...errors, ...parsed.errors] };
  return { records: parsed.records, errors };
}
