// The table owner must detect a wrong record even at the same work count.
// It must also detect a second scan that gives the correct preview.
import { beforeAll, expect, test } from 'bun:test';
import { runCases, verifyChecks, type CheckRecord } from './checks.ts';
import { SORT_CASES, SORT_FAULTS } from './sort-cases.ts';
import { MOVED, SORT_BOOK, SORT_KEYS, SORT_MOVE, SORT_SCAN, SORT_STRINGS } from './sites.ts';

const ids = [SORT_BOOK, SORT_KEYS, SORT_STRINGS, SORT_SCAN, SORT_MOVE, MOVED];
let records: CheckRecord[];
beforeAll(() => {
  records = runCases(SORT_CASES);
});

const casesFor = (name: string) => records.filter((r) => r.check === `table-ops.sort.${name}`);
const fault = (name: string) => runCases([SORT_FAULTS.find(([id]) => id === name)![1]()])[0]!;

test('each sort read has a verified transaction and a verified refusal', () => {
  expect(verifyChecks(records, ids)).toEqual([]);
  for (const id of ids) {
    const mine = records.filter((r) => r.id === id);
    expect(mine.some((r) => r.calls.appliedOps === 1)).toBe(true);
    expect(mine.some((r) => r.calls.refusedOps === 1)).toBe(true);
    for (const r of mine) expect(r.calls.transact).toBe(1);
  }
  expect(casesFor('stale-key').map((r) => r.id)).toEqual([SORT_BOOK, SORT_KEYS, SORT_STRINGS]);
  expect(casesFor('outside').map((r) => r.id)).toEqual(ids.slice(0, 4));
  expect(casesFor('late').map((r) => r.id)).toEqual(ids);
});

test('the last worksheet row changes the extent and keeps the work of the small table', () => {
  const small = casesFor('shared')[0]!;
  const sparse = casesFor('last-row')[0]!;
  expect(sparse.inputDigest).not.toBe(small.inputDigest);
  expect(sparse.calls).toEqual(small.calls);
  expect(sparse.calls).toMatchObject({
    sortRecords: 3,
    sortKeyCells: 6,
    sortComparisons: 1,
    sharedListBuilds: 1,
    sharedListVisits: 2,
    tablePreview: 3,
    'table.rowLookups': 3,
    'table.cellLookups': 3,
  });
});

test('each fault changes a verified result or a work count without throwing', () => {
  for (const [name, make] of SORT_FAULTS) {
    const wrong = runCases([make()]);
    expect(wrong.length).toBeGreaterThan(0);
    for (const r of wrong) {
      expect([name, r.actual === 'error', r.actual === r.expected]).toEqual([name, false, false]);
    }
  }
});

test('a stale preview keeps the work counts and returns the wrong record', () => {
  const wrong = fault('sort-stale-preview');
  expect(wrong.calls).toEqual(casesFor('shared')[0]!.calls);
  expect(wrong.actual).toContain('"preview":[[21,0],[22,2],[21,0]]');
  expect(wrong.expected).toContain('"preview":[[21,0],[22,2],[22,2]]');
});

test('a paint callback can return the right record after reading every record again', () => {
  const extra = fault('sort-paint-rescan');
  expect(extra.actual.split(';')[0]).toBe(extra.expected.split(';')[0]);
  expect(extra.calls['table.rowLookups']).toBe(3 + 6);
  // Only three rows exist, with four columns in the preview.
  expect(extra.calls['table.cellLookups']).toBe(3 + 3 * 4);
  expect(verifyChecks([extra], [extra.id])).toContain(
    'table-ops.site.sort-book table-ops.sort.shared: outcome is not verified'
  );
});
