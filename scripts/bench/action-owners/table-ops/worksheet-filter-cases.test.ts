// The table.filter work check of the worksheet filter. A range that names the whole grid must
// cost the same as the range of the list, and each control must change an outcome.

import { expect, test } from 'bun:test';
import { runCases, verifyChecks } from './checks.ts';
import { LIST_FILTER_CASES, LIST_FILTER_FAULTS } from './worksheet-filter-cases.ts';
import {
  FILTER_FLAG,
  LIST_FILTER_BOOK,
  LIST_FILTER_CHANGES,
  LIST_FILTER_OP_BOOK,
  LIST_FILTER_OP_SHEET,
  LIST_FILTER_PROBLEM,
  LIST_FILTER_ROWS,
  LIST_ITEMS_BOOK,
  LIST_ITEMS_SHEET,
} from './sites.ts';

const records = runCases(LIST_FILTER_CASES);
const calls = (name: string) =>
  records.find((r) => r.check === `table-ops.list-filter.${name}`)!.calls;

test('each read of the worksheet filter has two verified outcomes', () => {
  const ids = [
    LIST_FILTER_BOOK,
    LIST_FILTER_PROBLEM,
    LIST_FILTER_ROWS,
    LIST_FILTER_CHANGES,
    LIST_FILTER_OP_BOOK,
    LIST_FILTER_OP_SHEET,
    LIST_ITEMS_BOOK,
    LIST_ITEMS_SHEET,
    FILTER_FLAG,
  ];
  expect(verifyChecks(records, ids)).toEqual([]);
});

test('a range of the whole grid does the work of the four stored rows', () => {
  expect(calls('grid')).toEqual(calls('set'));
  expect(calls('grid')).toMatchObject({ filterRows: 4, filterKeyCells: 4, sheetIndexBuilds: 1 });
});

test('only the name of an advanced filter on the sheet of the list keeps the filter flag', () => {
  const actual = (name: string) =>
    records.find((r) => r.check === `table-ops.list-filter.${name}`)!.actual;
  expect(actual('flag')).toContain('"active":false');
  expect(actual('flag-advanced')).toContain('"active":true');
});

test('each control changes an outcome without an error', () => {
  for (const [name, make] of LIST_FILTER_FAULTS)
    for (const r of runCases([make()]))
      expect([name, r.actual === 'error', r.actual === r.expected]).toEqual([name, false, false]);
});
