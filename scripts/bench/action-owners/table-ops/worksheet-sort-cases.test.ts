// The table.filter work check of the sort of a worksheet filter. A range that names the whole grid
// must cost the same as the range of the list, and each control must change an outcome.

import { expect, test } from 'bun:test';
import { runCases, verifyChecks } from './checks.ts';
import { LIST_SORT_CASES, LIST_SORT_FAULTS } from './worksheet-sort-cases.ts';
import {
  LIST_FILTER_BOOK,
  LIST_FILTER_OP_BOOK,
  LIST_FILTER_OP_SHEET,
  LIST_FILTER_PROBLEM,
  LIST_ROWS_BOOK,
  LIST_ROWS_SHEET,
  LIST_SHEET_BOOK,
  LIST_SHEET_CELLS,
  MOVED,
  SORT_BOOK,
  SORT_KEYS,
  SORT_MOVE,
  SORT_SCAN,
} from './sites.ts';

const records = runCases(LIST_SORT_CASES);
const calls = (name: string) =>
  records.find((r) => r.check === `table-ops.list-sort.${name}`)!.calls;

test('each read of the worksheet sort has two verified outcomes', () => {
  const ids = [
    LIST_FILTER_OP_BOOK,
    LIST_FILTER_BOOK,
    LIST_FILTER_OP_SHEET,
    LIST_FILTER_PROBLEM,
    LIST_SHEET_BOOK,
    LIST_SHEET_CELLS,
    LIST_ROWS_BOOK,
    LIST_ROWS_SHEET,
    SORT_BOOK,
    SORT_KEYS,
    SORT_SCAN,
    SORT_MOVE,
    MOVED,
  ];
  expect(verifyChecks(records, ids)).toEqual([]);
});

test('a range of the whole grid does the work of the four stored rows', () => {
  expect(calls('grid')).toEqual(calls('up'));
  expect(calls('grid')).toMatchObject({ sortRecords: 4, sortKeyCells: 4, sortRowsMoved: 3 });
});

test('a refusal for the criteria or a stored sort state writes nothing', () => {
  expect(calls('filtered').touchedPartChecks).toBeUndefined();
  expect(calls('stored-state').sortKeyCells).toBeUndefined();
});

test('each control changes an outcome without an error', () => {
  for (const [name, make] of LIST_SORT_FAULTS)
    for (const r of runCases([make()]))
      expect([name, r.actual === 'error', r.actual === r.expected]).toEqual([name, false, false]);
});
