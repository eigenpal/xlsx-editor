// The table.filter work check covers the filter readers and their callers.
// A wrong page can cost the same as the correct one. A second scan can
// give the correct page. Check both work and result for each control.

import { beforeAll, expect, test } from 'bun:test';
import { join } from 'node:path';
import { runCases, verifyChecks, type CheckRecord } from './checks.ts';
import { diskInventory } from './disk-inventory.ts';
import { FILTER_CASES, FILTER_FAULTS } from './filter-cases.ts';
import {
  FILTER_APPLY_BOOK,
  FILTER_APPLY_GUARD,
  FILTER_APPLY_SHEET,
  FILTER_CHANGES,
  FILTER_GROW,
  FILTER_GUARD,
  FILTER_READ_BOOK,
  FILTER_READ_GUARD,
  FILTER_READ_SHEET,
  FILTER_REMOVE,
  ITEMS_BOOK,
  ITEMS_SHEET,
  SUMMARY_BOOK,
  SUMMARY_SHEET,
  VISIBILITY_BOOK,
  VISIBILITY_SHEET,
} from './sites.ts';

const SRC = 'packages/core/src/store/table-edit/filter.ts';
const SCOPE = 'packages/core/src/store/table-edit/filter-scope.ts';
const BLOCK = `${SRC}#sheetBlocker`;
const READ = `${SRC}#readTable`;
const SUMMARY = `${SRC}#filterSummary`;
const PATHS: readonly (readonly [string, readonly string[]])[] = [
  [FILTER_APPLY_GUARD, [BLOCK]],
  [FILTER_APPLY_SHEET, []],
  [FILTER_APPLY_BOOK, [`${SRC}#visibilityChanges`]],
  [FILTER_CHANGES, []],
  [FILTER_GROW, []],
  [FILTER_REMOVE, []],
  [FILTER_GUARD, []],
  [FILTER_READ_GUARD, [BLOCK]],
  [FILTER_READ_SHEET, []],
  [FILTER_READ_BOOK, []],
  [ITEMS_SHEET, [SUMMARY, READ, BLOCK]],
  [ITEMS_BOOK, [SUMMARY, READ]],
  [SUMMARY_SHEET, [READ, BLOCK]],
  [SUMMARY_BOOK, [READ]],
  [VISIBILITY_SHEET, [READ, BLOCK]],
  [VISIBILITY_BOOK, [READ]],
];
const ids = PATHS.map(([id]) => id);

let records: CheckRecord[];
beforeAll(() => {
  records = runCases(FILTER_CASES);
});

const casesFor = (name: string) => records.filter((r) => r.check === `table-ops.filter.${name}`);
const record = (name: string) => casesFor(name)[0]!;
const fault = (name: string) => runCases([FILTER_FAULTS.find(([id]) => id === name)![1]()])[0]!;

test('the inventory follows the same filter helpers as the checks', () => {
  const head = diskInventory(join(import.meta.dir, '../../../..'));
  const sites = head.consumers.filter((c) =>
    [SRC, SCOPE].some((file) => c.id.startsWith(`consumer:${file}#`))
  );
  expect(sites.map((c) => c.id).sort()).toEqual([...ids].sort());
  for (const [id, via] of PATHS)
    expect([id, sites.find((site) => site.id === id)?.via]).toEqual([id, via]);
});

test('each read has two verified outcomes and only the sites it reaches', () => {
  expect(verifyChecks(records, ids)).toEqual([]);
  expect(casesFor('items-invalid').map((r) => r.id)).toEqual([
    FILTER_GUARD,
    FILTER_READ_GUARD,
    SUMMARY_SHEET,
    ITEMS_SHEET,
  ]);
  expect(casesFor('visibility-invalid').map((r) => r.id)).toEqual([
    FILTER_GUARD,
    FILTER_READ_GUARD,
    VISIBILITY_SHEET,
  ]);
  for (const id of [
    FILTER_APPLY_GUARD,
    FILTER_APPLY_SHEET,
    FILTER_APPLY_BOOK,
    FILTER_CHANGES,
    FILTER_GROW,
    FILTER_REMOVE,
  ]) {
    const mine = records.filter((r) => r.id === id);
    expect(mine.some((r) => r.calls.appliedOps === 1)).toBe(true);
    expect(mine.some((r) => r.calls.refusedOps === 1)).toBe(true);
    for (const r of mine) expect(r.calls.transact).toBeGreaterThan(0);
  }
  expect(record('excluded-undecided').calls).toMatchObject({
    filterRows: 1,
    filterKeyCells: 2,
    refusedOps: 1,
  });
});

test('a sparse table costs the same unless a blank needs a new hidden row', () => {
  const sparse = record('sparse');
  expect(sparse.inputDigest).not.toBe(record('set').inputDigest);
  expect(sparse.calls).toEqual(record('set').calls);
  expect(sparse.calls).toMatchObject({ filterRows: 5, filterKeyCells: 5, visibilityRows: 5 });
  expect(record('hide-blanks').calls).toMatchObject({
    filterRows: 5,
    filterOutputRows: 2,
    filterRowsChanged: 5,
  });
  const blocked = record('bounded-output');
  expect(blocked.calls.refusedOps).toBe(1);
  expect(blocked.calls.filterOutputRows).toBeUndefined();
  expect(blocked.calls.touchedPartChecks).toBeUndefined();
});

test('a second page reuses the summary until a cell or the column changes', () => {
  for (const name of ['pages-edit', 'pages-column']) {
    const r = record(name);
    expect(r.calls).toMatchObject({
      tableFilterItems: 4,
      filterSummaryHits: 1,
      filterSummaryBuilds: 2,
      filterItemCells: name === 'pages-edit' ? 8 : 9,
    });
  }
  const stale = fault('items-stale');
  expect(stale.calls).toEqual(record('pages-edit').calls);
  expect(stale.inputDigest).toBe(record('pages-edit').inputDigest);
  expect(stale.actual).not.toBe(stale.expected);
  const extra = fault('items-rebuild');
  expect(extra.actual.split(';')[0]).toBe(extra.expected.split(';')[0]);
  expect(extra.calls).toMatchObject({ filterSummaryBuilds: 3, filterItemCells: 12 });
});

test('a paint callback can scan all five records and still give the same result', () => {
  const extra = fault('filter-paint-rescan');
  expect(extra.actual.split(';')[0]).toBe(extra.expected.split(';')[0]);
  expect(extra.calls['table.rowLookups']).toBe(5);
  expect(extra.calls['table.cellLookups']).toBe(5 * 3);
  expect(verifyChecks([extra], [extra.id])).toContain(
    'table-ops.site.filter-guard table-ops.filter.set: outcome is not verified'
  );
});

test('a clear that shows stored rows fails even with identical work and inputs', () => {
  const reveal = fault('filter-reveal-stored');
  const stored = record('clear-stored');
  expect(reveal.calls).toEqual(stored.calls);
  expect(reveal.inputDigest).toBe(stored.inputDigest);
  expect(reveal.expected).toContain('"hidden":[3,4,6]');
  expect(reveal.actual).toContain('"hidden":[4]');
});

test('a removal checks the rows of a filtered table until one has a session filter', () => {
  for (const kind of ['convert', 'delete']) {
    expect(record(`${kind}-filtered`).calls).toMatchObject({ filterOwnerRows: 2, refusedOps: 1 });
    expect(record(`${kind}-stored`).calls).toMatchObject({ filterOwnerRows: 5, appliedOps: 1 });
  }
});

test('a range change checks only the rows that decide it', () => {
  for (const kind of ['append', 'resize'])
    expect(record(`${kind}-filtered`).calls).toMatchObject({ filterOwnerRows: 2, refusedOps: 1 });
  expect(record('append-stored').calls).toMatchObject({ filterOwnerRows: 5, appliedOps: 1 });
  expect(record('resize-stored').calls).toMatchObject({ filterOwnerRows: 2, appliedOps: 1 });
});

test('each filter control changes an outcome or work count without throwing', () => {
  for (const [name, make] of FILTER_FAULTS) {
    const wrong = runCases([make()]);
    expect(wrong.length).toBeGreaterThan(0);
    for (const r of wrong) {
      expect([name, r.actual === 'error', r.actual === r.expected]).toEqual([name, false, false]);
    }
  }
});
