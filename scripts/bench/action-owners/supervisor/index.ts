// Executed action checks of the supervisor owner: the new routes and consumer sites of
// `packages/server/src/supervisor`, `residency` and `admission` (workbook-action-performance tasks
// 1.2 and 1.3, server-workbook-calculation task 1.3). `runChecks` runs a fixed list of small
// synthetic checks against the real code, binds each record to the fingerprint of the source that
// ran, and returns parsed evidence. Core-adapter checks run on every call; server-adapter checks
// run only when `browser` is true, as the outer command asks for noncore adapters.
//
// Errors are constant codes, with a case index or a check ID at most. They never hold a path, an
// identifier from a run, a value or a message from a thrown error.
import { resolve } from 'node:path';
import {
  parseEvidence,
  subjectsOf,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import { changedFamilies, currentDigests, type Family } from './harness.ts';
import type { Observation } from './observe.ts';
import { readScope, scopeFingerprints } from './source.ts';
import { changedAddedFamilies, currentAddedDigests, type AddedFamily } from './added-harness.ts';
import { withoutCalculationJoin } from '../workbook-read/calculation-sites.ts';
import { withoutSavePath } from '../workbook-save/subjects.ts';
import { SUPERVISOR_SUBJECTS, supervisorSubjectProblems } from './writer-subjects.ts';
import {
  changedWriterFamilies,
  currentWriterDigests,
  type WriterFamily,
} from './writer-harness.ts';

const ROOT = resolve(import.meta.dir, '../../../..');

export interface CheckResult {
  readonly records: OutcomeEvidence[];
  readonly errors: string[];
}

/** Runs the checks of the selected adapters. Imports the server code only here. */
async function observe(browser: boolean): Promise<{
  observations: Observation[];
  faults: string[];
  loaded: Map<Family, string>;
  loadedAdded: Map<AddedFamily, string>;
  loadedWriter: Map<WriterFamily, string>;
}> {
  const include = (adapter: 'core' | 'server') => adapter === 'core' || browser;
  const { capsuleChecks, CAPSULE_IDENTITY } = await import('./capsule-checks.ts');
  const { gateChecks, GATE_IDENTITY } = await import('./gate-checks.ts');
  const { regionChecks, REGION_IDENTITY } = await import('./region-checks.ts');
  const { supervisorChecks, SUPERVISOR_IDENTITY } = await import('./supervisor-checks.ts');
  const { workerLinkChecks, LINK_IDENTITY } = await import('./worker-link-checks.ts');
  const { faultControls, FAULTS_IDENTITY } = await import('./faults.ts');
  const { uploadChecks, UPLOAD_IDENTITY } = await import('./upload-checks.ts');
  const { commandChecks, COMMAND_IDENTITY } = await import('./command-checks.ts');
  const { addedFaultControls, ADDED_FAULTS_IDENTITY } = await import('./added-faults.ts');
  const { prepareChecks, PREPARE_IDENTITY } = await import('./prepare-checks.ts');
  const { writerFaultControls, WRITER_FAULTS_IDENTITY } = await import('./writer-faults.ts');
  const loaded = new Map<Family, string>(
    [
      CAPSULE_IDENTITY,
      GATE_IDENTITY,
      REGION_IDENTITY,
      SUPERVISOR_IDENTITY,
      LINK_IDENTITY,
      FAULTS_IDENTITY,
    ].map((i) => [i.family, i.digest])
  );
  const loadedAdded = new Map<AddedFamily, string>(
    [UPLOAD_IDENTITY, COMMAND_IDENTITY, ADDED_FAULTS_IDENTITY].map((i) => [i.family, i.digest])
  );
  const loadedWriter = new Map<WriterFamily, string>(
    [PREPARE_IDENTITY, WRITER_FAULTS_IDENTITY].map((i) => [i.family, i.digest])
  );
  const observations: Observation[] = [
    ...(await capsuleChecks(include)),
    ...(browser ? await gateChecks() : []),
    ...(await supervisorChecks()),
    ...(await workerLinkChecks()),
    ...(await regionChecks()),
    ...(await uploadChecks(include)),
    // Every command sink case runs on the `server` adapter.
    ...(include('server') ? await commandChecks() : []),
    // Every write preparation case runs on the `server` adapter.
    ...(include('server') ? await prepareChecks() : []),
  ];
  const faults = [
    ...(await faultControls(include)),
    ...(await addedFaultControls(include)),
    ...(await writerFaultControls(include)),
  ]
    .filter((f) => !f.detected)
    .map((f) => `supervisor.fault-undetected.${f.control}`);
  return { observations, faults, loaded, loadedAdded, loadedWriter };
}

/**
 * Runs the supervisor owner checks against the head inventory. A record names a subject only
 * when the inventory of the executed scope files gives it the head fingerprint, and only when the
 * scope files kept their bytes through the run.
 */
export async function runChecks(head: Inventory, browser: boolean): Promise<CheckResult> {
  const errors: string[] = [];
  // The abort listeners of a supervised save belong to the workbook save owner.
  for (const p of supervisorSubjectProblems(withoutCalculationJoin(withoutSavePath(head))))
    errors.push(`supervisor.subject-${p.code}${p.index >= 0 ? `.${p.index}` : ''}`);

  let before: ReturnType<typeof readScope>;
  try {
    before = readScope(ROOT);
  } catch {
    return { records: [], errors: [...errors, 'supervisor.source-unreadable'] };
  }
  const executed = scopeFingerprints(before);
  const subjects = subjectsOf(head);
  const bound = new Map<
    string,
    { kind: OutcomeEvidence['subject']['kind']; fingerprint: string }
  >();
  SUPERVISOR_SUBJECTS.forEach((fixed, index) => {
    const s = subjects.get(fixed.id);
    if (!s) return;
    if (executed.get(fixed.id) !== s.fingerprint) {
      errors.push(`supervisor.source-drift.${index}`);
      return;
    }
    bound.set(fixed.id, { kind: s.kind, fingerprint: s.fingerprint });
  });

  // The harness files hold the probe settings. They must be the same when the modules loaded,
  // before the run and after it, or the input digests would name settings that did not run.
  const harnessBefore = currentDigests();
  const addedBefore = currentAddedDigests();
  const writerBefore = currentWriterDigests();
  const { observations, faults, loaded, loadedAdded, loadedWriter } = await observe(browser);
  errors.push(...faults);
  const harnessChanged = [
    ...changedFamilies(loaded, harnessBefore, currentDigests()),
    ...changedAddedFamilies(loadedAdded, addedBefore, currentAddedDigests()),
    ...changedWriterFamilies(loadedWriter, writerBefore, currentWriterDigests()),
  ];
  if (harnessChanged.length > 0)
    return {
      records: [],
      errors: [...errors, ...harnessChanged.map((f) => `supervisor.harness-changed.${f}`)],
    };

  let after: string | undefined;
  try {
    after = readScope(ROOT).digest;
  } catch {
    after = undefined;
  }
  if (after !== before.digest)
    return { records: [], errors: [...errors, 'supervisor.source-changed'] };

  const records: OutcomeEvidence[] = [];
  for (const o of observations) {
    if (o.actual === 'error' || o.actual === 'timeout')
      errors.push(`supervisor.check-${o.actual}.${o.check}`);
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
  // subject that ran needs a control with another expected outcome.
  SUPERVISOR_SUBJECTS.forEach((fixed, index) => {
    if (!bound.has(fixed.id)) return;
    const mine = observations.filter((o) => o.id === fixed.id);
    for (const adapter of fixed.adapters) {
      if (adapter !== 'core' && !browser) continue;
      for (const state of fixed.states)
        if (!mine.some((o) => o.role === 'positive' && o.adapter === adapter && o.state === state))
          errors.push(`supervisor.state-missing.${index}.${adapter}.${state}`);
      const positive = new Set(mine.filter((o) => o.role === 'positive').map((o) => o.expected));
      if (
        !mine.some(
          (o) => o.role === 'control' && o.adapter === adapter && !positive.has(o.expected)
        )
      )
        errors.push(`supervisor.control-missing.${index}.${adapter}`);
    }
  });

  const parsed = parseEvidence({ schema: 1, records });
  if (!parsed.ok) return { records: [], errors: [...errors, ...parsed.errors] };
  return { records: parsed.records, errors };
}
