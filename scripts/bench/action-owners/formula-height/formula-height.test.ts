// The formula height checks: the core checks and both hosts run, each subject gets verified records
// for each of its adapters and states, and drift, a missing observation, a fault that changes
// nothing, and a bad probe output each fail.

import { beforeAll, describe, expect, test } from 'bun:test';
import { join } from 'node:path';
import {
  compareCoverage,
  subjectsOf,
  verify,
  type Inventory,
} from '../../action-inventory/index.ts';
import { diskInventory } from '../table-ops/disk-inventory.ts';
import { allChecks, coreChecks, FAULTS, hostChecks } from './cases.ts';
import { bindRows, readProbe, runChecks, type HeightRow } from './index.ts';
import { HEIGHT_SUBJECTS, subjectDrift, subjectOf } from './subjects.ts';

const ROOT = join(import.meta.dir, '../../../..');
let head: Inventory;
beforeAll(() => {
  head = diskInventory(ROOT);
}, 60_000);

/** Rows that observe what each check expects, with each fault detected. */
const passing = (): HeightRow[] =>
  allChecks().map((check) => ({
    check,
    actual: check.expected,
    faults: Object.fromEntries(check.faults.map((f) => [f, 'changed'])),
  }));
const bind = (rows: HeightRow[], inv = head) => bindRows(inv, rows, 'input');

describe('runChecks', () => {
  test('without a browser, runs the core checks only', async () => {
    const { records, errors } = await runChecks(head, false);
    expect(errors).toEqual([]);
    expect(records.map((r) => r.check)).toEqual(coreChecks().map((k) => k.check));
  }, 120_000);

  test('verifies each subject for each of its adapters and states', async () => {
    const { records, errors } = await runChecks(head, true);
    expect(errors).toEqual([]);
    expect(records).toHaveLength(allChecks().length);
    expect(new Set(records.map((r) => r.inputDigest)).size).toBe(records.length);
    const subjects = subjectsOf(head);
    const report = compareCoverage({ head, evidence: records, now: '2026-12-23' });
    for (const s of HEIGHT_SUBJECTS) {
      const mine = records.filter((r) => r.subject.id === s.id);
      expect(verify(subjects.get(s.id)!, mine)).toMatchObject({ state: 'verified', missing: [] });
      expect(report.subjects.find((r) => r.id === s.id)?.status).toBe('verified');
    }
    expect(JSON.stringify(records)).not.toContain(ROOT);
  }, 600_000);
});

describe('the checks', () => {
  test('each has its own name, a required state and a fault', () => {
    const checks = allChecks();
    expect(new Set(checks.map((k) => k.check)).size).toBe(checks.length);
    for (const k of checks) {
      const s = subjectOf(k.subject);
      expect([k.check, s?.runtimes.includes(k.runtime), s?.states.includes(k.state)]).toEqual([
        k.check,
        true,
        true,
      ]);
      expect([k.check, k.faults.length > 0]).toEqual([k.check, true]);
    }
    expect([...new Set(checks.flatMap((k) => k.faults))].sort()).toEqual([...FAULTS].sort());
  });

  test('both hosts run the same checks with the same answers', () => {
    const answers = (host: 'react' | 'vue') =>
      hostChecks(host).map((k) => [k.check.replaceAll(host, ''), k.expected]);
    expect(answers('react')).toEqual(answers('vue'));
  });
});

describe('bindRows', () => {
  const id = allChecks().find((k) => k.subject === 'press' && k.runtime === 'vue')!.check;
  const withRow = (change: Partial<HeightRow>) =>
    passing().map((r) => (r.check.check === id ? { ...r, ...change } : r));

  test('a missing or another observation fails, and its record shows it', () => {
    const bound = bind(withRow({ actual: undefined }));
    expect(bound.errors).toEqual(['formula-height: unverified ' + id]);
    expect(bound.records.find((r) => r.check === id)?.actual).toBe('missing');
    expect(bind(withRow({ actual: {} })).errors).toEqual(['formula-height: unverified ' + id]);
  });

  test('a fault that changes nothing, or has no observation, fails', () => {
    const { check } = passing().find((r) => r.check.check === id)!;
    for (const faults of [{}, Object.fromEntries(check.faults.map((f) => [f, check.expected]))])
      expect(bind(withRow({ faults })).errors).toEqual(
        check.faults.map((f) => `formula-height: undetected ${f} ${id}`)
      );
  });

  test('a subject that drifted gets no record', () => {
    const { id: gone } = subjectOf('press')!;
    const drifted = { ...head, routes: head.routes.filter((r) => r.id !== gone) };
    const bound = bind(passing(), drifted);
    expect(bound.errors).toEqual(['formula-height: missing subject press']);
    expect(bound.records.some((r) => r.subject.id === gone)).toBe(false);
    const changed = {
      ...head,
      routes: head.routes.map((r) => (r.id === gone ? { ...r, adapters: ['react' as const] } : r)),
    };
    expect(subjectDrift(changed).errors).toEqual([
      'formula-height: changed kind, adapters or states press',
    ]);
  });

  // An ordinal names a position, so another binding of the same handler can take the ID.
  test('a key binding whose ID names another source gets no record', () => {
    const pinned = HEIGHT_SUBJECTS.filter((s) => s.source !== undefined);
    expect(pinned.map((s) => s.key)).toEqual([
      'field-down',
      'control-take',
      'control-rows',
      'control-limit',
    ]);
    for (const s of pinned) {
      const other = pinned.find((p) => p.id !== s.id)!;
      const moved = {
        ...head,
        dynamic: head.dynamic.map((d) =>
          d.id === s.id ? { ...d, fingerprint: subjectsOf(head).get(other.id)!.fingerprint } : d
        ),
      };
      const bound = bind(passing(), moved);
      expect(bound.errors).toEqual(['formula-height: changed source ' + s.key]);
      expect(bound.records.some((r) => r.subject.id === s.id)).toBe(false);
    }
  });
});

describe('readProbe', () => {
  const checks = hostChecks('vue');
  const observed = Object.fromEntries(checks.map((k) => [k.check, k.expected]));
  const faults = Object.fromEntries(
    checks.map((k) => [k.check, Object.fromEntries(k.faults.map((f) => [f, 'changed']))])
  );
  const line = (v: object) =>
    JSON.stringify({ schema: 1, host: 'vue', observed, faults, ...v }) + '\n';
  const errorsOf = (text: string) => readProbe('vue', text).errors;

  test('reads the fixed checks of a probe line', () => {
    expect(readProbe('vue', line({}))).toEqual({ observed, faults, errors: [] });
  });

  test('refuses other output with a constant code', () => {
    expect(errorsOf('no json')).toEqual(['formula-height: vue probe output is not JSON']);
    expect(errorsOf(line({ error: 'x' }))).toEqual(['formula-height: vue probe failed']);
    for (const other of [{ host: 'react' }, { observed: [] }, { faults: null }, { schema: 2 }])
      expect(errorsOf(line(other))).toEqual(['formula-height: vue probe output has another shape']);
    const unknown = ['formula-height: vue probe output has an unknown check'];
    expect(errorsOf(line({ observed: { ...observed, injected: 1 } }))).toEqual(unknown);
    const first = checks[0]!.check;
    expect(errorsOf(line({ faults: { ...faults, [first]: { injected: 1 } } }))).toEqual(unknown);
  });
});
