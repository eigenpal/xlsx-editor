// Run calculation checks alongside the original reader checks. Keep their
// test inputs independent so neither family can change the other's proof.
import {
  buildInventory,
  parseEvidence,
  subjectsOf,
  workingTree,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import { ROOT, harnessDigest } from '../supervisor/harness.ts';
import { withoutSavePath } from '../workbook-save/subjects.ts';
import { runChecks as readChecks, faultRuns as readFaults, type CheckResult } from './index.ts';
import { HOST, SESSION, JOIN, subjectProblems } from './calculation-sites.ts';
import {
  signalChecks,
  signalDigest,
  signalFaults,
  loadedSignalDigest,
} from './calculation-checks.ts';

export type { CheckResult };
const ids = [SESSION, HOST, JOIN];
const source = () =>
  harnessDigest([
    'packages/server/src/workbook-access/calculations.ts',
    'packages/server/src/workbook-access/supervised-edits.ts',
    'packages/server/src/supervisor/calculation-coordinator.ts',
    'packages/server/src/supervisor/supervisor.ts',
  ]);
const loadedSource = source();

export async function faultRuns() {
  return [...(await readFaults()), ...(await signalFaults())];
}

export async function runChecks(head: Inventory, browser: boolean): Promise<CheckResult> {
  const ordinary = await readChecks(
    {
      ...head,
      consumers: head.consumers.filter((c) => !ids.includes(c.id)),
    },
    browser
  );
  const errors = [...ordinary.errors];
  for (const p of subjectProblems(withoutSavePath(head))) {
    const code = `workbook-read.subject-${p.code}${p.index >= 0 ? '.' + p.index : ''}`;
    if (!errors.includes(code)) errors.push(code);
  }
  if (!browser) return { records: ordinary.records, errors };
  const expected = subjectsOf(head);
  const executed = subjectsOf(buildInventory(workingTree(ROOT)));
  const stable = () => loadedSource === source() && loadedSignalDigest === signalDigest();
  const drift = () => ({
    records: ordinary.records,
    errors: [...errors, 'workbook-read.calculation-changed'],
  });
  if (!stable()) return drift();
  const observations = await signalChecks();
  for (const f of await signalFaults())
    if (!f.detected) errors.push('workbook-read.fault-undetected.' + f.control);
  if (!stable()) return drift();

  const records: OutcomeEvidence[] = [...ordinary.records];
  for (const id of ids) {
    const subject = expected.get(id);
    if (!subject || subject.fingerprint !== executed.get(id)?.fingerprint) {
      errors.push('workbook-read.calculation-source-drift.' + ids.indexOf(id));
      continue;
    }
    const mine = observations.filter((o) => o.id === id);
    const positive = mine.filter((o) => o.role === 'positive');
    for (const state of subject.states)
      if (!positive.some((o) => o.state === state))
        errors.push('workbook-read.calculation-state-missing.' + state);
    if (!mine.some((o) => o.role === 'control' && !positive.some((p) => p.expected === o.expected)))
      errors.push('workbook-read.calculation-control-missing');
    for (const o of mine) {
      if (o.actual !== o.expected) errors.push('workbook-read.failed.' + o.check);
      records.push({
        subject: { kind: subject.kind, id },
        fingerprint: subject.fingerprint,
        check: o.check,
        adapter: o.adapter,
        state: o.state,
        inputDigest: o.inputDigest,
        expected: o.expected,
        actual: o.actual,
      });
    }
  }
  const parsed = parseEvidence({ schema: 1, records });
  return parsed.ok ? { records, errors } : { records: [], errors: [...errors, ...parsed.errors] };
}
