// The formula command checks: the core and both hosts run, each subject gets verified records in
// each of its states, and drift, a missing observation, a fault that changes nothing, a source
// that a fault no longer matches, and a bad probe output each fail.

import { beforeAll, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { subjectsOf, type Inventory } from '../../action-inventory/index.ts';
import { bindRows, type SubmenuRow } from '../submenu/index.ts';
import { readProbe } from '../submenu/run.ts';
import { HOSTS } from '../submenu/subjects.ts';
import { diskInventory } from '../table-ops/disk-inventory.ts';
import { allChecks, checksOf } from './cases.ts';
import { FAULTS, patchedFiles, patchSource } from './faults.ts';
import { FORMULA_ROWS, formulaProbe, runChecks } from './index.ts';
import { FORMULA_SUBJECTS, formulaDrift, RUNTIMES, subjectOf } from './subjects.ts';

const ROOT = join(import.meta.dir, '../../../..');
let head: Inventory;
beforeAll(() => {
  head = diskInventory(ROOT);
}, 60_000);

/** Rows that observe what each check expects, with each fault detected. */
const passing = (): SubmenuRow[] =>
  allChecks().map((check) => ({
    check,
    actual: check.expected,
    faults: Object.fromEntries(check.faults.map((f) => [f, 'changed'])),
  }));
const bind = (rows: SubmenuRow[], inv = head) => bindRows(inv, rows, 'input', FORMULA_ROWS);

describe('runChecks', () => {
  test('without a browser, runs the core checks only', async () => {
    const { records, errors } = await runChecks(head, false);
    expect(errors).toEqual([]);
    expect(records.map((r) => r.check)).toEqual(checksOf('core').map((k) => k.check));
  }, 480_000);

  test('verifies each subject in each of its states and adapters', async () => {
    const { records, errors } = await runChecks(head, true);
    expect(errors).toEqual([]);
    expect(records).toHaveLength(allChecks().length);
    expect(records.every((r) => r.actual === r.expected)).toBe(true);
    const subjects = subjectsOf(head);
    for (const s of FORMULA_SUBJECTS) {
      const mine = records.filter((r) => r.subject.id === s.id && r.adapter === s.runtime);
      expect([...new Set(mine.map((r) => r.state))].sort()).toEqual([...s.states].sort());
      expect(new Set(mine.map((r) => r.expected)).size).toBeGreaterThan(1);
      expect(mine.every((r) => r.fingerprint === subjects.get(s.id)?.fingerprint)).toBe(true);
    }
  }, 1_440_000);
});

test('each check has its own name, a required state and a fault, and every fault runs', () => {
  const checks = allChecks();
  expect(new Set(checks.map((k) => k.check)).size).toBe(checks.length);
  for (const k of checks) {
    const required = subjectOf(k.runtime, k.subject)?.states.includes(k.state);
    expect([k.check, required, k.faults.length > 0]).toEqual([k.check, true, true]);
  }
  for (const host of HOSTS) {
    const used = [...checksOf('core'), ...checksOf(host)].flatMap((k) => k.faults);
    expect([...new Set(used)].sort()).toEqual([...FAULTS].sort());
  }
});

describe('bindRows', () => {
  const id = 'formula-commands.vue.undo.editable.press.bar';

  test('a missing or another observation fails, and its record shows it', () => {
    const at = (actual: unknown) =>
      passing().map((r) => (r.check.check === id ? { ...r, actual } : r));
    const bound = bind(at(undefined));
    expect(bound.errors).toEqual(['formula-commands: unverified ' + id]);
    expect(bound.records.find((r) => r.check === id)?.actual).toBe('missing');
    // Undo cancels the edit: the defect that the step of the open formula repaired.
    const { expected } = checksOf('vue').find((k) => k.check === id)!;
    const canceled = { ...(expected as object), text: null, focus: 'grid' };
    expect(bind(at(canceled)).errors).toEqual(['formula-commands: unverified ' + id]);
  });

  test('a fault that changes nothing, or has no observation, fails', () => {
    const rows = passing().map((r) =>
      r.check.check === id ? { ...r, faults: { ...r.faults, noStep: r.check.expected } } : r
    );
    expect(bind(rows).errors).toEqual(['formula-commands: undetected noStep ' + id]);
    const none = passing().map((r) => (r.check.check === id ? { ...r, faults: {} } : r));
    expect(bind(none).errors).toHaveLength(5);
  });

  test('a subject that drifted gets no record', () => {
    const press = subjectOf('react', 'tab')!.id;
    const gone = { ...head, routes: head.routes.filter((r) => r.id !== press) };
    const errors = ['formula-commands: missing subject react.tab'];
    expect(formulaDrift(gone).errors).toEqual(errors);
    const bound = bind(passing(), gone);
    expect(bound.records.some((r) => r.subject.id === press)).toBe(false);
    expect(bound.errors).toEqual(errors);
    // A row of the menu that both adapters share must keep both.
    const shared = subjectOf('react', 'undo')!.id;
    const one = head.routes.map((r) =>
      r.id === shared ? { ...r, adapters: ['react' as const] } : r
    );
    expect(formulaDrift({ ...head, routes: one }).errors).toEqual(
      HOSTS.map((h) => `formula-commands: changed kind, adapters or states ${h}.undo`)
    );
    // The reads of a slot in core, too.
    const read = subjectOf('core', 'styles')!.id;
    const consumers = head.consumers.filter((c) => c.id !== read);
    expect(formulaDrift({ ...head, consumers }).errors).toEqual([
      'formula-commands: missing subject core.styles',
    ]);
  });
});

test('a source that a fault does not match fails', () => {
  for (const runtime of RUNTIMES)
    for (const file of patchedFiles(runtime)) {
      const text = readFileSync(join(ROOT, file), 'utf8');
      expect(patchSource(runtime, file, text)).not.toBe(text);
      expect(() => patchSource(runtime, file, '')).toThrow();
      expect(() => patchSource(runtime, file, text + text)).toThrow();
    }
});

test('a probe names only the checks and the faults of this group', () => {
  const checks = checksOf('react');
  const observed = Object.fromEntries(checks.map((k) => [k.check, k.expected]));
  const line = { schema: 1, host: 'react', run: 'source', observed, faults: {} };
  const read = (v: object) =>
    readProbe('react', 'source', JSON.stringify({ ...line, ...v }), formulaProbe(checksOf));
  expect(read({})).toEqual({ observed, faults: {}, errors: [] });
  expect(read({ error: 'x' }).errors).toEqual(['formula-commands: react source probe failed']);
  const unknown = ['formula-commands: react source probe output has an unknown check'];
  expect(read({ observed: { ...observed, injected: 1 } }).errors).toEqual(unknown);
  const first = checks[0]!.check;
  expect(read({ faults: { [first]: { injected: 1 } } }).errors).toEqual(unknown);
});
