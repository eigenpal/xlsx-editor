import { expect, test } from 'bun:test';
import { buildInventory, workingTree } from '../../action-inventory/index.ts';
import { CASES, observe, runChecks } from './index.ts';

const ROOT = new URL('../../../../', import.meta.url).pathname;

test('each case gives its amount and binds to its site', async () => {
  const head = buildInventory(workingTree(ROOT), { cache: new Map() });
  const { records, errors } = await runChecks(head);
  expect(errors).toEqual([]);
  expect(records.map((r) => [r.check, r.actual, r.subject.id])).toEqual(
    CASES.map((k) => [k.check, k.expected, k.site])
  );
  expect((await runChecks({ ...head, consumers: [] })).errors).toEqual([
    'displayed-precision.drift',
  ]);
}, 60_000);

test('a run that ignores the setting changes every outcome', () => {
  for (const k of CASES) expect(observe({ ...k, fullPrecision: 1 })).toBe('total-2001');
});
