import { beforeAll, describe, expect, test } from 'bun:test';
import { resolve } from 'node:path';
import type { Inventory } from '../../action-inventory/index.ts';
import { sheetIndex } from '../../../../packages/core/src/store/index.ts';
import { unpack } from '../connection-reads/fixture.ts';
import { diskInventory } from '../table-ops/disk-inventory.ts';
import { book } from './book.ts';
import { CASES, SIZES, type Result } from './cases.ts';
import { bind, collect, drift, type Observed } from './index.ts';
import { SITES } from './sites.ts';
import { sitesOf, traced } from './trace.ts';

const ROOT = resolve(import.meta.dir, '../../../..');
let head: Inventory;
let seen: Observed;
beforeAll(async () => {
  head = diskInventory(ROOT);
  seen = await collect();
}, 120_000);

const resultOf = (name: string): Result => seen.results.find((r) => r.name === name)!;
/** The observed run with one case in place of its own. */
const swap = (name: string, change: Partial<Result>): Observed => ({
  ...seen,
  results: seen.results.map((r) => (r.name === name ? { ...r, ...change } : r)),
});

describe('the measured reads', () => {
  test('each case makes its planned reads, in order, at both sizes', () => {
    for (const { name, expected, actual } of seen.results)
      expect([name, actual]).toEqual([name, expected]);
  });

  test('the commands of an editor reach the same reads', () => {
    expect(seen.route.actual).toEqual(seen.route.expected);
  });

  test('the size of the list changes no warm read but the search for a first amount', () => {
    const work = (name: string, k: number) =>
      resultOf(name).actual[k]!.reads.map((r) => [
        r.sites[0],
        r.builds,
        r.at ? r.at.split(' ').length : 0,
        r.rows ? r.rows.split(' ').length : 0,
      ]);
    for (const { name } of CASES) expect([name, work(name, 1)]).toEqual([name, work(name, 0)]);
    const rows = (name: string) =>
      resultOf(name).actual.map((o) => o.reads.find((r) => r.sites[0] === 'holdsAmounts.s1')!.rows);
    expect(rows('link')).toEqual(['2', '2']);
    expect(rows('text-column')).toEqual(SIZES.map((last) => `2-${last}`));
  });

  test('a cold run builds each index once, and gives the answer of the warm run', () => {
    for (const [warm, cold] of [
      ['amount', 'amount-cold'],
      ['link', 'link-cold'],
      ['refused', 'refused-cold'],
      ['inserted', 'inserted-cold'],
    ] as const)
      for (const k of SIZES.keys()) {
        const [a, b] = [resultOf(warm).actual[k]!, resultOf(cold).actual[k]!];
        expect(b.told).toEqual(a.told);
        expect(a.reads.reduce((n, r) => n + r.builds, 0)).toBe(0);
        // The workbook index, and the index of each sheet: an insert also reads the named cell.
        expect(b.reads.filter((r) => r.builds === 1).map((r) => r.cells > 0)).toEqual(
          warm === 'inserted' ? [true, false, true] : [false, true]
        );
      }
  });
});

describe('the binding', () => {
  test('gives each of the 94 sites records with two outcomes, and one for the editor', () => {
    const { records, errors } = bind(head, seen);
    expect(errors).toEqual([]);
    expect(SITES.length).toBe(94);
    for (const { id, site } of SITES) {
      const own = records.filter((r) => r.subject.id === id);
      expect([site, own.every((r) => r.actual === r.expected)]).toEqual([site, true]);
      const cases = own.filter((r) => !r.check.endsWith('.editor'));
      expect(own.length - cases.length).toBe(1);
      expect(new Set(cases.map((r) => r.expected)).size).toBeGreaterThan(1);
      expect(new Set(own.map((r) => r.inputDigest)).size).toBe(own.length);
    }
  });

  test('refuses a missing case, a missing or repeated read, and another answer', () => {
    const { actual } = resultOf('link');
    const [small, large] = actual as [(typeof actual)[number], (typeof actual)[number]];
    const [first] = small.reads;
    for (const changed of [
      { ...seen, results: seen.results.slice(1) },
      { ...seen, results: [...seen.results, seen.results[0]!] },
      swap('link', { actual: [{ ...small, reads: small.reads.slice(1) }, large] }),
      swap('link', { actual: [{ ...small, reads: [first!, ...small.reads] }, large] }),
      swap('link', { actual: [{ ...small, told: { steps: null, below: null } }, large] }),
      { ...seen, route: { ...seen.route, reads: [] } },
      { ...seen, route: { ...seen.route, actual: seen.route.actual.slice(1) } },
    ]) {
      const { records, errors } = bind(head, changed);
      expect(errors.length).toBeGreaterThan(0);
      expect(records).toEqual([]);
    }
  });

  test('refuses a new, missing or changed site of the source files', () => {
    const [own] = head.consumers.filter((c) => c.id === SITES[0]!.id);
    const others = head.consumers.filter((c) => c !== own);
    expect(drift(head)).toEqual([]);
    for (const consumers of [
      others,
      [...head.consumers, { ...own!, id: `${own!.id}0` }],
      [...others, { ...own!, via: ['packages/core/src/editor/filter-row-amounts.ts#other'] }],
    ]) {
      expect(drift({ ...head, consumers }).length).toBe(1);
      expect(bind({ ...head, consumers }, seen).records).toEqual([]);
    }
    expect(bind({ ...head, complete: false }, seen).records).toEqual([]);
  });
});

describe('the trace', () => {
  test('keeps no read of another module, and puts each method back', () => {
    const { get, set } = WeakMap.prototype;
    const { part, sheet } = unpack(book({ last: 5 }));
    const { answer, reads } = traced(() => sheetIndex(part), String);
    expect([answer === sheet, reads]).toEqual([true, []]);
    expect(() =>
      traced(() => {
        throw new Error('stop');
      }, String)
    ).toThrow('stop');
    expect([WeakMap.prototype.get === get, WeakMap.prototype.set === set]).toEqual([true, true]);
    expect(Object.hasOwn(sheet.cells, 'get')).toBe(false);
  });

  test('refuses a call that is not a known site', () => {
    const file = 'packages/core/src/editor/filter-row-notices.ts';
    const call = (line: number) => () => sitesOf('sheetIndex', [{ file, name: 'x', line }]);
    expect(call(1)).toThrow('filter-rows.trace.unit');
    expect(sitesOf('sheetIndex', [{ file: 'packages/core/src/x.ts', name: 'x', line: 1 }])).toEqual(
      []
    );
  });
});

describe('injected faults', () => {
  // Each fault keeps what the notices say, so only the measured work can show it.
  for (const [fault, cases] of [
    ['none', []],
    ['every-record', ['link', 'name-of-records']],
    ['no-memo', ['text-column']],
    ['no-run-end', ['amounts-after-note']],
    ['last-again', ['amount-above-saved']],
    ['every-row', ['amount', 'next-amount']],
    ['second-read', ['refused', 'cleared', 'shown-change']],
    ['second-workbook', ['inserted', 'inserted-below']],
  ] as const)
    test(`${fault} changes ${cases.length ? cases.join(', ') : 'no case'}`, async () => {
      const child = Bun.spawn(
        [process.execPath, resolve(import.meta.dir, 'fault-child.ts'), fault],
        { cwd: ROOT, stdout: 'pipe', stderr: 'pipe' }
      );
      const text = await new Response(child.stdout).text();
      expect(await child.exited).toBe(0);
      const { changed, sameAnswers } = JSON.parse(text) as {
        changed: string[];
        sameAnswers: boolean;
      };
      expect(sameAnswers).toBe(true);
      expect(cases.filter((name) => !changed.includes(name))).toEqual([]);
      if (fault === 'none') expect(changed).toEqual([]);
    }, 120_000);
});
