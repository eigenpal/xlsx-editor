import { beforeAll, describe, expect, test } from 'bun:test';
import { resolve } from 'node:path';
import { totalsOver } from '../../../../packages/core/src/editor/filter-row-counts.ts';
import type { Inventory } from '../../action-inventory/index.ts';
import { unpack } from '../connection-reads/fixture.ts';
import { diskInventory } from '../table-ops/disk-inventory.ts';
import type { Result } from './cases.ts';
import { countBook } from './count-book.ts';
import { COUNT_CASES } from './count-cases.ts';
import { COUNT_SITES, COUNTS_FILE, KEPT_SITES } from './count-sites.ts';
import { bind, collectCount, COUNT, drift, type Observed } from './index.ts';
import type { ToldCount } from './run.ts';
import { sitesOf, traced, type Read } from './trace.ts';

const ROOT = resolve(import.meta.dir, '../../../..');
let head: Inventory;
let seen: Observed<ToldCount>;
beforeAll(async () => {
  head = diskInventory(ROOT);
  seen = await collectCount();
}, 120_000);

const resultOf = (name: string): Result<ToldCount> => seen.results.find((r) => r.name === name)!;
/** The observed run with one case in place of its own. */
const swap = (name: string, change: Partial<Result<ToldCount>>): Observed<ToldCount> => ({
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

  test('the size of the list changes no read but one walk of a column and of the cells', () => {
    const helpers = new Set(['formulasIn.s1', 'formulasOf.s1', 'groupColumns.s1']);
    for (const { name, actual } of seen.results) {
      const [small, large] = actual.map((o) =>
        o.reads.map((r) => [
          r.sites.join(' '),
          r.builds,
          r.at !== '',
          r.kept,
          helpers.has(r.sites[0]!) ? '' : r.rows,
        ])
      );
      expect([name, large]).toEqual([name, small]);
    }
  });

  test('one answer walks a column of a sheet once', () => {
    for (const { name, actual } of seen.results)
      for (const { reads } of actual) {
        const walks = reads.filter((r) => r.sites[0] === 'formulasIn.s1' && !r.kept);
        // The columns C and D.
        expect([name, walks.length <= 2]).toEqual([name, true]);
      }
  });
});

describe('the binding', () => {
  test('gives each of the 56 sites records with two outcomes, and one for the editor', () => {
    const { records, errors } = bind(head, seen, COUNT);
    expect(errors).toEqual([]);
    expect(COUNT_SITES.sites.length).toBe(56);
    for (const { id, site } of COUNT_SITES.sites) {
      const own = records.filter((r) => r.subject.id === id);
      expect([site, own.every((r) => r.actual === r.expected)]).toEqual([site, true]);
      const cases = own.filter((r) => !r.check.endsWith('.editor'));
      expect(own.length - cases.length).toBe(1);
      expect(new Set(cases.map((r) => r.expected)).size).toBeGreaterThan(1);
      expect(new Set(own.map((r) => r.inputDigest)).size).toBe(own.length);
    }
  });

  test('refuses a missing case, a missing or repeated read, and another answer', () => {
    const { actual } = resultOf('check-missing');
    const [small, large] = actual as [(typeof actual)[number], (typeof actual)[number]];
    const [first] = small.reads;
    for (const changed of [
      { ...seen, results: seen.results.slice(1) },
      swap('check-missing', { actual: [{ ...small, reads: small.reads.slice(1) }, large] }),
      swap('check-missing', { actual: [{ ...small, reads: [first!, ...small.reads] }, large] }),
      swap('check-missing', { actual: [{ ...small, told: { steps: null, below: null } }, large] }),
      { ...seen, route: { ...seen.route, reads: [] } },
      { ...seen, route: { ...seen.route, actual: seen.route.actual.slice(1) } },
    ]) {
      const { records, errors } = bind(head, changed, COUNT);
      expect(errors.length).toBeGreaterThan(0);
      expect(records).toEqual([]);
    }
  });

  test('refuses an index read at a site whose helper has the answer', () => {
    for (const site of KEPT_SITES) {
      const calls = seen.route.reads.filter((r) => r.sites.includes(site));
      expect([site, calls.length > 0, calls.every((r) => r.kept)]).toEqual([site, true, true]);
      const { kept: _kept, ...read } = calls[0]!;
      const reads: Read[] = [...seen.route.reads, read];
      const { records, errors } = bind(head, { ...seen, route: { ...seen.route, reads } }, COUNT);
      expect(errors).toContain(`filter-rows.count.${site}.editor`);
      expect(records).toEqual([]);
    }
  });

  test('refuses a new or missing site of the source files', () => {
    const [own] = head.consumers.filter((c) => c.id === COUNT_SITES.sites[0]!.id);
    const others = head.consumers.filter((c) => c !== own);
    expect(drift(head, COUNT)).toEqual([]);
    for (const consumers of [others, [...head.consumers, { ...own!, id: `${own!.id}0` }]]) {
      expect(drift({ ...head, consumers }, COUNT).length).toBe(1);
      expect(bind({ ...head, consumers }, seen, COUNT).records).toEqual([]);
    }
  });
});

describe('the trace', () => {
  test('counts the cells of a walk, and puts each method back', () => {
    const { get, set } = WeakMap.prototype;
    const { pkg, part, sheet } = unpack(countBook({ last: 5, totals: { D3: 'SUM(C2:C3)' } }));
    const list = { pkg, part, name: 'Bank', range: [0, 0, 4, 3] as const };
    const { answer, reads } = traced(() => totalsOver(list, 3, 1), String, COUNT);
    expect(answer).toEqual([]);
    expect(reads.find((r) => r.walked !== undefined)?.walked).toBe(sheet.cells.size);
    expect([WeakMap.prototype.get === get, WeakMap.prototype.set === set]).toEqual([true, true]);
    for (const own of ['get', 'values']) expect(Object.hasOwn(sheet.cells, own)).toBe(false);
  });

  test('refuses a chain that ends before an exported function', async () => {
    // `cellIn` is no exported function, so a call of it has a caller in the file.
    const text = await Bun.file(resolve(ROOT, COUNTS_FILE)).text();
    const line = text.split('\n').findIndex((l) => l.startsWith('const cellIn')) + 2;
    const frames = [{ file: COUNTS_FILE, name: 'cellIn', line }];
    expect(() => sitesOf('sheetIndex', frames, COUNT)).toThrow('filter-rows.trace.open');
  });
});

describe('injected faults', () => {
  // The first ones keep what the notices say, so only the measured work can show them. The last two
  // give a wrong answer: a missing payment looks counted, and a payment that the user left out
  // comes back.
  for (const [fault, cases, sameAnswers] of [
    ['count-none', [], true],
    ['column-again', ['fill-missing', 'fill-share', 'check-missing'], true],
    ['formulas-again', ['check-twice'], true],
    ['blocker-again', ['change'], true],
    ['rows-above', ['check-accepted', 'check-share'], true],
    ['check-again', ['check-known'], true],
    ['second-list', ['fill-empty', 'answer-left'], true],
    ['any-day', ['fill-missing', 'check-missing'], false],
    ['answer-lost', ['check-left', 'check-left-two'], false],
  ] as const)
    test(`${fault} changes ${cases.length ? cases.join(', ') : 'no case'}`, async () => {
      const child = Bun.spawn(
        [process.execPath, resolve(import.meta.dir, 'fault-child.ts'), fault],
        { cwd: ROOT, stdout: 'pipe', stderr: 'pipe' }
      );
      const text = await new Response(child.stdout).text();
      expect(await child.exited).toBe(0);
      const got = JSON.parse(text) as { changed: string[]; sameAnswers: boolean; woken: string[] };
      expect(got.sameAnswers).toBe(sameAnswers);
      expect(cases.filter((name) => !got.changed.includes(name))).toEqual([]);
      if (fault === 'count-none') expect(got.changed).toEqual([]);
      // Without the kept rows, each of these sites reads the index.
      expect(got.woken).toEqual(fault === 'column-again' ? [...KEPT_SITES].sort() : []);
    }, 120_000);
});

test('each case has a name of its own', () => {
  expect(new Set(COUNT_CASES.map((k) => k.name)).size).toBe(COUNT_CASES.length);
});
