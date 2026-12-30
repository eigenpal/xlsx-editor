// The field caret checks: both hosts run, each of the five formula bar subjects gets verified
// records in each of its states, and drift, a missing observation, a fault that changes nothing,
// and a bad probe output each fail.

import { beforeAll, describe, expect, test } from 'bun:test';
import { join } from 'node:path';
import {
  compareCoverage,
  parseEvidence,
  subjectsOf,
  verify,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import { diskInventory } from '../table-ops/disk-inventory.ts';
import {
  FAULTS,
  RIGHT_TO_LEFT,
  TWO_LINES,
  caretBook,
  fieldCaretChecks,
  perFault,
  readProbe,
  runInput,
  type Observed,
  type ProbeRun,
} from './cases.ts';
import { bindRuns, inputOf, runChecks } from './index.ts';
import { FIELD_CARET_SUBJECTS, subjectDrift, type Host } from './subjects.ts';

const ROOT = join(import.meta.dir, '../../../..');
let inventory: Inventory;
const head = () => inventory;
beforeAll(() => {
  inventory = diskInventory(ROOT);
}, 60_000);

/** A probe run of `host` that observes what each check expects, with each fault detected. */
function passing(host: Host) {
  const checks = fieldCaretChecks().filter((k) => k.host === host);
  return {
    observed: Object.fromEntries(checks.map((k) => [k.check, k.expected])) as Observed,
    controls: perFault((f): Observed =>
      Object.fromEntries(
        checks.filter((k) => k.faults.includes(f)).map((k) => [k.check, 'changed'])
      )
    ),
    errors: [] as string[],
  };
}
const bind = (runs: Partial<Record<Host, ProbeRun>> = {}, inv = head()) =>
  bindRuns(
    inv,
    fieldCaretChecks(),
    { react: passing('react'), vue: passing('vue'), ...runs },
    'input'
  );

describe('runChecks', () => {
  let full: { records: OutcomeEvidence[]; errors: string[] };
  beforeAll(async () => {
    full = await runChecks(head(), true);
  }, 400_000);

  test('without a browser, checks the subject list only', async () => {
    expect(await runChecks(head(), false)).toEqual({ records: [], errors: [] });
  });

  test('verifies each subject in each of its states', () => {
    const { records, errors } = full;
    expect(errors).toEqual([]);
    expect(records).toHaveLength(40);
    expect(parseEvidence({ schema: 1, records }).ok).toBe(true);
    const subjects = subjectsOf(head());
    const report = compareCoverage({ head: head(), evidence: records, now: '2026-12-22' });
    for (const s of FIELD_CARET_SUBJECTS) {
      const mine = records.filter((r) => r.subject.id === s.id);
      expect(verify(subjects.get(s.id)!, mine)).toMatchObject({ state: 'verified', missing: [] });
      expect(report.subjects.find((r) => r.id === s.id)?.status).toBe('verified');
      for (const state of s.states) {
        const outcomes = mine.filter((r) => r.state === state).map((r) => r.expected);
        expect(new Set(outcomes).size).toBeGreaterThanOrEqual(2);
      }
    }
    expect(report.findings.filter((f) => f.code === 'obsolete-evidence')).toEqual([]);
  });

  test('each record has its own check and input, and holds no text of the workbook', () => {
    const { records } = full;
    expect(new Set(records.map((r) => r.check)).size).toBe(records.length);
    expect(new Set(records.map((r) => r.inputDigest)).size).toBe(records.length);
    const text = JSON.stringify(records);
    for (const word of [TWO_LINES.slice(3), RIGHT_TO_LEFT, ROOT]) expect(text).not.toContain(word);
  });
});

describe('the checks', () => {
  test('an editable and a read-only field have different answers', () => {
    const answers = (state: string) =>
      fieldCaretChecks()
        .filter((k) => k.state === state)
        .map((k) => JSON.stringify(k.expected));
    const readOnly = new Set(answers('read-only'));
    expect(answers('editable').filter((a) => readOnly.has(a))).toEqual([]);
  });

  test('each check names a fault, and each fault has a check', () => {
    expect(fieldCaretChecks().filter((k) => k.faults.length === 0)).toEqual([]);
    const named = new Set(fieldCaretChecks().flatMap((k) => k.faults));
    expect([...named].sort()).toEqual([...FAULTS].sort());
  });

  test('another workbook or size changes the input', () => {
    const now = inputOf(caretBook(), runInput());
    expect(inputOf(caretBook(), runInput())).toBe(now);
    expect(inputOf(caretBook(), { ...runInput(), WIDTH: 121 })).not.toBe(now);
    expect(inputOf(caretBook().slice(1), runInput())).not.toBe(now);
  });
});

describe('bindRuns', () => {
  const id = 'field-caret.vue.press.read-only.shadow-extend';

  test('a missing or other observation fails, and its record shows it', () => {
    const lost = passing('vue');
    delete lost.observed[id];
    const bound = bind({ vue: lost });
    expect(bound.errors).toEqual(['field-caret: unverified ' + id]);
    expect(bound.records.find((r) => r.check === id)?.actual).toBe('missing');
    const other = passing('vue');
    other.observed[id] = passing('vue').observed['field-caret.vue.press.editable.shadow-extend'];
    expect(bind({ vue: other }).errors).toEqual(['field-caret: unverified ' + id]);
  });

  test('a fault that changes nothing, or has no observation, fails', () => {
    const run = passing('vue');
    run.controls.hostFocus[id] = run.observed[id];
    delete run.controls.deaf[id];
    expect(bind({ vue: run }).errors).toEqual([
      'field-caret: undetected deaf ' + id,
      'field-caret: undetected hostFocus ' + id,
    ]);
  });

  test('a probe that failed verifies nothing', () => {
    const failed = readProbe('react', '{"schema":1,"error":"exit"}');
    const { records, errors } = bind({ react: failed });
    expect(errors[0]).toBe('field-caret: react probe failed');
    const mine = records.filter((r) => r.adapter === 'react');
    expect(mine).toHaveLength(10);
    expect(mine.every((r) => r.actual === 'missing')).toBe(true);
  });

  test('a subject that drifted gets no record', () => {
    const { id: gone } = FIELD_CARET_SUBJECTS[2]!;
    const without = { ...head(), routes: head().routes.filter((r) => r.id !== gone) };
    const missing = ['field-caret: missing subject vue-release'];
    expect(subjectDrift(without).errors).toEqual(missing);
    const bound = bind({}, without);
    expect(bound.records.some((r) => r.subject.id === gone)).toBe(false);
    expect(bound.errors).toEqual(missing);
    const changed = {
      ...head(),
      routes: head().routes.map((r) =>
        r.id === gone ? { ...r, states: ['editable' as const] } : r
      ),
    };
    expect(bind({}, changed).errors).toEqual([
      'field-caret: changed source, adapters or states vue-release',
    ]);
    expect(bind({}, changed).records.some((r) => r.subject.id === gone)).toBe(false);
  });
});

test('a change to the document listener needs its checks', () => {
  const { id } = FIELD_CARET_SUBJECTS.find((s) => s.part === 'listener')!;
  // The base holds another text of the bar, as before a change to it.
  const consumers = head().consumers.map((c) =>
    c.id === id ? { ...c, fingerprint: '0'.repeat(64) } : c
  );
  const found = (evidence: readonly OutcomeEvidence[]) =>
    compareCoverage({
      head: head(),
      base: { ...head(), consumers },
      evidence,
      now: '2026-01-01',
    }).findings.filter((f) => f.subject === id);
  const { records } = bind();
  const unverified = { code: 'changed-unverified', severity: 'fail', subject: id } as const;
  expect(found(records)).toEqual([]);
  // The checks of its cleanup, or of three of its four states, do not cover it.
  expect(found(records.filter((r) => r.subject.id !== id))).toEqual([unverified]);
  for (const state of ['active', 'inactive', 'reopened', 'disposed'])
    expect(found(records.filter((r) => r.subject.id !== id || r.state !== state))).toEqual([
      unverified,
    ]);
  // A listener that stays after the bar goes fails its check.
  const check = 'field-caret.vue.listener.disposed.open-edit';
  const run = passing('vue');
  run.observed[check] = { listening: 1, heard: 1, top: 7, editing: true, lines: [2, 26] };
  const leaked = bind({ vue: run });
  expect(leaked.errors).toEqual(['field-caret: unverified ' + check]);
  expect(found(leaked.records)).toEqual([
    { code: 'failed-outcome', severity: 'fail', subject: id, detail: check },
  ]);
  // A site that the inventory lost gets no record.
  const gone = { ...head(), consumers: head().consumers.filter((c) => c.id !== id) };
  expect(bind({}, gone).errors).toEqual(['field-caret: missing subject vue-listener']);
  expect(bind({}, gone).records.some((r) => r.subject.id === id)).toBe(false);
});

describe('readProbe', () => {
  const { observed, controls } = passing('vue');
  const line = (v: object) => JSON.stringify({ schema: 1, host: 'vue', ...v }) + '\n';

  test('reads the fixed checks of a probe line', () => {
    const read = readProbe('vue', line({ observed, controls }));
    expect(read).toEqual({ observed, controls, errors: [] });
  });

  test('refuses other output with a constant code', () => {
    const errorsOf = (text: string) => readProbe('vue', text).errors;
    expect(errorsOf('no json')).toEqual(['field-caret: vue probe output is not JSON']);
    expect(errorsOf(line({ error: 'probe-failed' }))).toEqual(['field-caret: vue probe failed']);
    expect(errorsOf(line({ host: 'react', observed, controls }))).toEqual([
      'field-caret: vue probe output has another shape',
    ]);
    const unknown = ['field-caret: vue probe output has an unknown check'];
    const extra = readProbe('vue', line({ observed: { ...observed, injected: 1 }, controls }));
    expect(extra.errors).toEqual(unknown);
    expect(Object.keys(extra.observed)).not.toContain('injected');
    expect(errorsOf(line({ observed, controls: { ...controls, other: {} } }))).toEqual(unknown);
  });
});
