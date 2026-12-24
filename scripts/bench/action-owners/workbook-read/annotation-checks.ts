// The new read has its own fixtures and input digest. Keep all prior
// reader inputs fixed, including the edit and cancellation checks.
import {
  buildInventory,
  parseEvidence,
  subjectsOf,
  workingTree,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import { ROOT, harnessDigest } from '../supervisor/harness.ts';
import { code, runCase } from '../supervisor/observe.ts';
import { buildXlsx, c, row } from '../../../fixtures/builder.ts';
import {
  RunCounter,
  resolveEngineLimits,
} from '../../../../packages/server/src/formula-engine/engine-limits.ts';
import { snapshotCellSource } from '../../../../packages/server/src/workbook-source/sheet-reader.ts';
import { openWorkbookSnapshot } from '../../../../packages/server/src/workbook-source/snapshot.ts';
import {
  FIXED_SUBJECTS as original,
  subjectProblems as earlierProblems,
  runChecks as earlierChecks,
  type CheckResult,
} from './table-areas-checks.ts';
import type { FixedSubject } from './subjects.ts';

export type { CheckResult };
const id =
  'consumer:packages/server/src/workbook-source/inspect-positions.ts#inspectPositions:store.sharedStringItems:1';
const site: FixedSubject = { id, kind: 'consumer', adapters: ['server'], states: ['active'] };
export const FIXED_SUBJECTS = [...original, site];
const otherReads = (head: Inventory) => ({
  ...head,
  consumers: head.consumers.filter((c) => c.id !== id),
});
function problems(head: Inventory) {
  const actual = subjectsOf(head).get(id);
  const index = original.length;
  const errors: ReturnType<typeof earlierProblems> = [];
  if (!actual) return [{ code: 'missing' as const, index }];
  if (actual.kind !== 'consumer') errors.push({ code: 'kind', index });
  if (actual.adapters.length !== 1 || actual.adapters[0] !== 'server')
    errors.push({ code: 'adapters', index });
  if (actual.states.length !== 1 || actual.states[0] !== 'active')
    errors.push({ code: 'states', index });
  return errors;
}
export function subjectProblems(head: Inventory) {
  return [...earlierProblems(otherReads(head)), ...problems(head)];
}

export const ANNOTATION_FILES = Object.freeze([
  'scripts/bench/action-owners/workbook-read/annotation-checks.ts',
  'scripts/bench/action-owners/supervisor/observe.ts',
  'scripts/bench/action-owners/supervisor/harness.ts',
  'scripts/fixtures/builder.ts',
]);
const digest = () => harnessDigest(ANNOTATION_FILES);
const source = () =>
  harnessDigest([
    'packages/server/src/workbook-source/inspect-positions.ts',
    'packages/server/src/workbook-source/snapshot.ts',
    'packages/server/src/workbook-source/sheet-reader.ts',
    'packages/server/src/formula-engine/engine-limits.ts',
    'packages/core/src/cascade/values.ts',
  ]);
const initial = digest(),
  loaded = source();

// x:rPh (CT_PhoneticRun, 18.4.6) belongs to the selected x:si
// (CT_Rst, 18.4.8). Identical base text can carry different readings.
function fixture(index: number) {
  const item = (reading: string) =>
    '<si><t>生</t><rPh sb="0" eb="1"><t>' + reading + '</t></rPh></si>';
  return buildXlsx({
    rawStrings: [item('せい'), item('なま'), '<si><t>生</t></si>'],
    sheets: [{ name: 'Readings', rows: row(1, [c('A1', index, { t: 's' })]) }],
  });
}
function observe(bytes: Uint8Array) {
  const opened = openWorkbookSnapshot(bytes);
  if (!opened.ok) throw Error('open');
  const { snapshot } = opened;
  const reader = snapshotCellSource(snapshot);
  if (!reader?.phonetic) throw Error('no reader');
  const value = reader.phonetic(
    snapshot.sheets[0]!.id,
    0,
    0,
    new RunCounter(resolveEngineLimits())
  );
  return code([
    ['matched', value === 'なま' ? 'yes' : 'no'],
    ['absent', value === undefined ? 'yes' : 'no'],
  ]);
}
const good = 'matched-yes.absent-no';
export function wrongItemDetected() {
  return observe(fixture(0)) === 'matched-no.absent-no';
}

export async function runChecks(head: Inventory, active: boolean): Promise<CheckResult> {
  const ordinary = await earlierChecks(otherReads(head), active);
  const errors = [
    ...ordinary.errors,
    ...problems(head).map((p) => 'workbook-read.subject-' + p.code + '.' + p.index),
  ];
  const subject = subjectsOf(head).get(id);
  if (!active || !subject) return { records: ordinary.records, errors };
  const live = subjectsOf(buildInventory(workingTree(ROOT))).get(id);
  const stable = () =>
    initial === digest() && loaded === source() && subject.fingerprint === live?.fingerprint;
  const drift = () => ({
    records: ordinary.records,
    errors: [...errors, 'workbook-read.annotation-changed'],
  });
  if (!stable()) return drift();
  const records: OutcomeEvidence[] = [...ordinary.records];
  for (const [index, key, role, expected] of [
    [1, 'item', 'positive', good],
    [2, 'absent', 'control', 'matched-no.absent-yes'],
  ] as const) {
    const bytes = fixture(index);
    const check = 'workbook-read.source.phonetic.' + key;
    const row = await runCase({
      id,
      check,
      adapter: 'server',
      state: 'active',
      role,
      expected,
      input: { harness: initial, fixture: bytes, check },
      run: async () => observe(bytes),
    });
    if (row.actual !== expected) errors.push('workbook-read.failed.' + check);
    records.push({
      subject: { kind: subject.kind, id },
      fingerprint: subject.fingerprint,
      check,
      adapter: row.adapter,
      state: row.state,
      inputDigest: row.inputDigest,
      expected,
      actual: row.actual,
    });
  }
  if (!wrongItemDetected()) errors.push('workbook-read.fault-undetected.phonetic-wrong-index');
  if (!stable()) return drift();
  const parsed = parseEvidence({ schema: 1, records });
  return parsed.ok ? { records, errors } : { records: [], errors: [...errors, ...parsed.errors] };
}
