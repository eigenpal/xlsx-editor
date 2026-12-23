// The submenu checks: the core checks and both hosts run, each subject gets verified records in
// each of its states, and drift, a missing observation, a fault that changes nothing, a source
// that a fault no longer matches, and a bad probe output each fail.

import { beforeAll, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { subjectsOf, type Inventory } from '../../action-inventory/index.ts';
import { diskInventory } from '../table-ops/disk-inventory.ts';
import { allChecks, coreChecks, hostChecks } from './cases.ts';
import { FAULTS, patchParts } from './faults.ts';
import { bindRows, runChecks, type SubmenuRow } from './index.ts';
import { readProbe } from './run.ts';
import { HOSTS, SUBMENU_SUBJECTS, subjectDrift, subjectOf } from './subjects.ts';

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
const bind = (rows: SubmenuRow[], inv = head) => bindRows(inv, rows, 'input');

describe('runChecks', () => {
  test('without a browser, runs the core checks only', async () => {
    const { records, errors } = await runChecks(head, false);
    expect(errors).toEqual([]);
    expect(records.map((r) => r.check)).toEqual(coreChecks().map((k) => k.check));
  });

  test('verifies each subject in each of its states', async () => {
    const { records, errors } = await runChecks(head, true);
    expect(errors).toEqual([]);
    expect(records).toHaveLength(allChecks().length);
    expect(records.every((r) => r.actual === r.expected)).toBe(true);
    const subjects = subjectsOf(head);
    for (const s of SUBMENU_SUBJECTS) {
      const mine = records.filter((r) => r.subject.id === s.id);
      expect([...new Set(mine.map((r) => r.adapter))]).toEqual([s.runtime]);
      expect([...new Set(mine.map((r) => r.state))].sort()).toEqual([...s.states].sort());
      expect(new Set(mine.map((r) => r.expected)).size).toBeGreaterThan(1);
      expect(mine.every((r) => r.fingerprint === subjects.get(s.id)?.fingerprint)).toBe(true);
    }
  }, 960_000);
});

describe('the checks', () => {
  test('each has its own name, a required state and a fault', () => {
    const checks = allChecks();
    expect(new Set(checks.map((k) => k.check)).size).toBe(checks.length);
    for (const k of checks) {
      expect([k.check, subjectOf(k.runtime, k.subject)?.states.includes(k.state)]).toEqual([
        k.check,
        true,
      ]);
      expect([k.check, k.faults.length > 0]).toEqual([k.check, true]);
    }
  });

  test('each host runs every fault, except the one of the rows that only one adapter reads', () => {
    for (const host of HOSTS) {
      const used = new Set(hostChecks(host).flatMap((k) => k.faults));
      const own = FAULTS.filter((f) => host === 'vue' || f !== 'keepOpen');
      expect([...used].sort()).toEqual([...own].sort());
    }
  });
});

describe('bindRows', () => {
  const id = 'submenu.vue.press.editable.after-hover';

  test('a missing or another observation fails, and its record shows it', () => {
    const rows = passing().map((r) => (r.check.check === id ? { ...r, actual: undefined } : r));
    const bound = bind(rows);
    expect(bound.errors).toEqual(['submenu: unverified ' + id]);
    expect(bound.records.find((r) => r.check === id)?.actual).toBe('missing');
    const other = passing().map((r) => (r.check.check === id ? { ...r, actual: 'open' } : r));
    expect(bind(other).errors).toEqual(['submenu: unverified ' + id]);
  });

  test('a fault that changes nothing, or has no observation, fails', () => {
    const rows = passing().map((r) =>
      r.check.check === id ? { ...r, faults: { toggle: r.check.expected } } : r
    );
    expect(bind(rows).errors).toEqual([
      'submenu: undetected noPress ' + id,
      'submenu: undetected toggle ' + id,
    ]);
  });

  test('a subject that drifted gets no record', () => {
    const gone = subjectOf('react', 'press')!.id;
    const drifted = { ...head, routes: head.routes.filter((r) => r.id !== gone) };
    expect(subjectDrift(drifted).errors).toEqual(['submenu: missing subject react.press']);
    const bound = bind(passing(), drifted);
    expect(bound.records.some((r) => r.subject.id === gone)).toBe(false);
    expect(bound.errors).toEqual(['submenu: missing subject react.press']);
  });
});

test('a source that a fault does not match fails', () => {
  for (const host of HOSTS) {
    const text = readFileSync(join(ROOT, `packages/${host}/src/menu/parts.tsx`), 'utf8');
    expect(patchParts(host, text)).not.toBe(text);
    const changed = text.replace(`e.pointerType === 'mouse' && close()`, 'close()');
    expect(changed).not.toBe(text);
    expect(() => patchParts(host, changed)).toThrow();
  }
});

describe('readProbe', () => {
  const checks = hostChecks('vue');
  const observed = Object.fromEntries(checks.map((k) => [k.check, k.expected]));
  const faults = Object.fromEntries(
    checks.map((k) => [k.check, Object.fromEntries(k.faults.map((f) => [f, 'changed']))])
  );
  const line = (v: object) =>
    JSON.stringify({ schema: 1, host: 'vue', run: 'faults', observed, faults, ...v }) + '\n';
  const errorsOf = (text: string) => readProbe('vue', 'faults', text).errors;

  test('reads the fixed checks of a probe line', () => {
    expect(readProbe('vue', 'faults', line({}))).toEqual({ observed, faults, errors: [] });
  });

  test('refuses other output with a constant code', () => {
    expect(errorsOf('no json')).toEqual(['submenu: vue faults probe output is not JSON']);
    expect(errorsOf(line({ error: 'x' }))).toEqual(['submenu: vue faults probe failed']);
    for (const other of [{ host: 'react' }, { run: 'source' }, { observed: [] }])
      expect(errorsOf(line(other))).toEqual(['submenu: vue faults probe output has another shape']);
    const unknown = ['submenu: vue faults probe output has an unknown check'];
    expect(errorsOf(line({ observed: { ...observed, injected: 1 } }))).toEqual(unknown);
    const first = checks[0]!.check;
    expect(errorsOf(line({ faults: { ...faults, [first]: { injected: 1 } } }))).toEqual(unknown);
  });
});
