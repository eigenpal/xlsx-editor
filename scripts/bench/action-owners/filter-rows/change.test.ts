import { beforeAll, describe, expect, test } from 'bun:test';
import { resolve } from 'node:path';
import type { Inventory } from '../../action-inventory/index.ts';
import { diskInventory } from '../table-ops/disk-inventory.ts';
import { CHANGE_CASES } from './change-cases.ts';
import { CHANGE_SITES } from './change-sites.ts';
import { bind, CHANGE, collectChange, drift, type Observed } from './index.ts';
import type { ToldCount } from './run.ts';

const ROOT = resolve(import.meta.dir, '../../../..');
let head: Inventory;
let seen: Observed<ToldCount>;
beforeAll(async () => {
  head = diskInventory(ROOT);
  seen = await collectChange();
}, 120_000);

describe('the measured reads of a changed key', () => {
  test('are the planned ones, in order, at both sizes and in an editor', () => {
    for (const { name, expected, actual } of seen.results)
      expect([name, actual]).toEqual([name, expected]);
    expect(seen.route.actual).toEqual(seen.route.expected);
  });

  test('visit no row for a change of another column after the first one', () => {
    const { actual } = seen.results.find((r) => r.name === 'amount-again')!;
    for (const { reads } of actual)
      expect(reads.map((r) => [r.rows, r.at, r.builds])).toEqual([['', '', 0]]);
  });

  test('give each site two outcomes, and one for the editor', () => {
    expect(drift(head, CHANGE)).toEqual([]);
    const { records, errors } = bind(head, seen, CHANGE);
    expect(errors).toEqual([]);
    for (const { id, site } of CHANGE_SITES.sites) {
      const own = records.filter((r) => r.subject.id === id);
      expect([site, own.length > 2]).toEqual([site, true]);
    }
    const results = seen.results.slice(1);
    expect(bind(head, { ...seen, results }, CHANGE).records).toEqual([]);
  });

  test('come from cases with names of their own', () => {
    expect(new Set(CHANGE_CASES.map((k) => k.name)).size).toBe(CHANGE_CASES.length);
  });
});

describe('injected faults', () => {
  for (const [fault, cases, sameAnswers] of [
    ['change-none', [], true],
    ['keys-again', ['amount-again', 'new-day-again'], true],
    ['keys-old', ['amount-after-formula'], true],
    ['day-alone', ['day-of-total'], false],
  ] as const)
    test(`${fault} changes ${cases.length ? cases.join(', ') : 'no case'}`, async () => {
      const child = Bun.spawn(
        [process.execPath, resolve(import.meta.dir, 'fault-child.ts'), fault],
        { cwd: ROOT, stdout: 'pipe', stderr: 'pipe' }
      );
      const text = await new Response(child.stdout).text();
      expect(await child.exited).toBe(0);
      const got = JSON.parse(text) as { changed: string[]; sameAnswers: boolean };
      expect(got.sameAnswers).toBe(sameAnswers);
      expect(cases.filter((name) => !got.changed.includes(name))).toEqual([]);
      if (fault === 'change-none') expect(got.changed).toEqual([]);
    }, 120_000);
});
