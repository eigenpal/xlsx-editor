// The selection totals checks: the core reads and both hosts run, each subject gets verified
// records in each of its states, and drift, a missing observation, an undetected fault, and a bad
// probe output each fail.

import { beforeAll, describe, expect, test } from 'bun:test';
import { resolve } from 'node:path';
import type { Inventory } from '../../action-inventory/index.ts';
import { diskInventory } from '../table-ops/disk-inventory.ts';
import { CORE_CHECKS, PAGE_CHECKS, readProbe, totalsBook, type Run } from './cases.ts';
import { runCoreChecks } from './core-checks.ts';
import { bindRows, runChecks, undetected } from './index.ts';
import { TOTALS_SUBJECTS } from './subjects.ts';

let head: Inventory;
beforeAll(() => {
  head = diskInventory(resolve(import.meta.dir, '../../../..'));
}, 60_000);

const ALL = [...CORE_CHECKS, ...PAGE_CHECKS];
const RAN = ['core', 'react', 'vue'] as const;
const rows = (actual: (check: string, expected: object) => unknown = (_, e) => e) =>
  ALL.map((check) => ({ check, actual: actual(check.check, check.expected), input: totalsBook() }));

describe('runChecks', () => {
  test('without a browser, verifies the two reads only', async () => {
    const { records, errors } = await runChecks(head, false);
    expect(errors).toEqual([]);
    expect(records.map((r) => r.check)).toEqual(CORE_CHECKS.map((k) => k.check));
  });

  test('with a browser, verifies each subject in each of its states', async () => {
    const { records, errors } = await runChecks(head, true);
    expect(errors).toEqual([]);
    expect(records).toHaveLength(12);
    for (const s of TOTALS_SUBJECTS)
      for (const state of s.states) {
        const mine = records.filter((r) => r.subject.id === s.id && r.state === state);
        expect(mine).toHaveLength(2);
        expect(mine.every((r) => r.adapter === s.adapter && r.actual === r.expected)).toBe(true);
        expect(new Set(mine.map((r) => r.expected)).size).toBe(2);
      }
    expect(JSON.stringify(records)).not.toMatch(/Sum|505|No totals/);
  }, 400_000);
});

describe('bindRows', () => {
  test('a missing or other observation fails, and its record shows it', () => {
    const gone = 'selection-totals.vue.read-only.reason';
    const missing = bindRows(
      head,
      rows((k, e) => (k === gone ? undefined : e)),
      RAN
    );
    expect(missing.errors).toEqual(['selection-totals: unverified ' + gone]);
    expect(missing.records.find((r) => r.check === gone)?.actual).toBe('missing');
    const other = 'selection-totals.hidden.active.first';
    const wrong = rows((k, e) => (k === other ? { ...e, sum: 777 } : e));
    expect(bindRows(head, wrong, RAN).errors).toEqual(['selection-totals: unverified ' + other]);
  });

  test('a repeated check, and a state with one check only, fail', () => {
    const all = rows();
    expect(bindRows(head, [...all, all[0]!], RAN).errors).toEqual([
      'selection-totals: duplicate record ' + ALL[0]!.check,
    ]);
    const one = all.filter((r) => r.check.check !== 'selection-totals.react.editable.reason');
    expect(bindRows(head, one, RAN).errors).toEqual([
      'selection-totals: no other outcome for react editable',
    ]);
  });

  test('a subject that drifted gets no record', () => {
    const { id } = TOTALS_SUBJECTS.find((s) => s.key === 'vue')!;
    const route = head.routes.find((r) => r.id === id)!;
    const others = head.routes.filter((r) => r.id !== id);
    for (const [routes, code] of [
      [others, 'missing subject'],
      [[...others, { ...route, states: ['active'] as const }], 'changed adapters or states'],
      [[...others, { ...route, adapters: ['react'] as const }], 'changed adapters or states'],
    ] as const) {
      const bound = bindRows({ ...head, routes }, rows(), RAN);
      expect(bound.errors).toEqual([`selection-totals: ${code} vue`]);
      expect(bound.records.some((r) => r.subject.id === id)).toBe(false);
    }
  });
});

test('a fault with no observation, or with the expected outcome, is not detected', () => {
  const run = runCoreChecks();
  expect(undetected(CORE_CHECKS, run)).toEqual([]);
  const line = `selection-totals: undetected shown fault ${CORE_CHECKS[0]!.check}`;
  const none: Run = { ...run, faults: { ...run.faults, shown: {} } };
  expect(undetected(CORE_CHECKS, none)).toContain(line);
  const same: Run = { ...run, faults: { ...run.faults, shown: run.observed } };
  expect(undetected(CORE_CHECKS, same)).toContain(line);
});

test('the probe output is read by its fixed keys only', () => {
  const mine = PAGE_CHECKS.filter((k) => k.adapter === 'vue');
  const observed = Object.fromEntries(mine.map((k) => [k.check, k.expected]));
  const good = { schema: 1, host: 'vue', observed, elsewhere: {}, native: {} };
  const line = (v: unknown) => readProbe('vue', JSON.stringify(v) + '\n');
  expect(line(good)).toEqual({ observed, faults: { elsewhere: {}, native: {} }, errors: [] });
  const failed = (code: string) => ({ observed: {}, faults: {}, errors: [code] });
  expect(readProbe('vue', 'no json')).toEqual(
    failed('selection-totals: vue probe output is not JSON')
  );
  expect(line({ schema: 1, error: 'probe-failed' })).toEqual(
    failed('selection-totals: vue probe failed')
  );
  expect(line({ ...good, host: 'react' })).toEqual(
    failed('selection-totals: vue probe output has another shape')
  );
  expect(line({ ...good, native: { injected: 1 } })).toEqual(
    failed('selection-totals: vue probe output has an unknown check')
  );
});
