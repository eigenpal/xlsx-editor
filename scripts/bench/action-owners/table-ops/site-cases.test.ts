// Tests of the cell index read checks of the table ops (`site-cases.ts`): each site is in the
// inventory on the call path that its cases take, each site is verified by two outcomes, and every
// seeded absence or wrong destination (`faults.ts`) changes the outcome of its check.

import { beforeAll, describe, expect, test } from 'bun:test';
import { join } from 'node:path';
import type { Inventory } from '../../action-inventory/index.ts';
import { SOURCE_CASES } from './cases.ts';
import { runCases, verifyChecks, type CheckRecord } from './checks.ts';
import { diskInventory } from './disk-inventory.ts';
import { FAULTS, faultControls } from './faults.ts';
import { runChecks } from './index.ts';
import { SITE_CASES } from './site-cases.ts';
import {
  CELLS_NEW,
  CELLS_OLD,
  CELLS_ROWS,
  GUARD_AMBIGUOUS,
  GUARD_ROWS,
  GUARD_SITE,
  LIST_BLOCKER,
  LIST_CREATE,
  LIST_ONE,
  LIST_ONE_CREATE,
  LIST_TABLE_OP,
  SITES,
  WRAPPED,
} from './sites.ts';

const ROOT = join(import.meta.dir, '../../../..');
const SRC = 'packages/core/src/store/table-edit';
const APPLY = `${SRC}/apply.ts`;
const GUARD = `${SRC}/header-guard.ts`;

/** The new sites, with the helpers that the inventory follows from each to its read. */
const PATHS: readonly (readonly [string, readonly string[]])[] = [
  [LIST_BLOCKER, []],
  [LIST_CREATE, [`${APPLY}#listBlocker`]],
  [LIST_ONE_CREATE, [`${APPLY}#createTable`, `${APPLY}#listBlocker`]],
  [LIST_ONE, [`${APPLY}#listBlocker`]],
  [LIST_TABLE_OP, [`${APPLY}#applyOne`, `${APPLY}#listBlocker`]],
  [CELLS_ROWS, [`${GUARD}#rowsChanged`]],
  [CELLS_OLD, []],
  [CELLS_NEW, []],
  [
    GUARD_SITE,
    [`${GUARD}#wrappedRejection`, `${GUARD}#headerCellsChanged`, `${GUARD}#rowsChanged`],
  ],
  [GUARD_AMBIGUOUS, [`${GUARD}#headerCellsChanged`, `${GUARD}#rowsChanged`]],
  [GUARD_ROWS, [`${GUARD}#rowsChanged`]],
  [WRAPPED, [`${GUARD}#headerCellsChanged`, `${GUARD}#rowsChanged`]],
];
const NEW = PATHS.map(([id]) => id);

let head: Inventory;
let records: CheckRecord[];

beforeAll(() => {
  head = diskInventory(ROOT);
  records = runCases(SOURCE_CASES);
});

describe('cell index read sites', () => {
  test('each site is in the inventory on the call path that its cases take', () => {
    for (const [id, via] of PATHS) {
      const site = head.consumers.find((c) => c.id === id);
      expect([id, site?.via]).toEqual([id, via]);
      expect(SITES[id]).toBeDefined();
    }
  });

  test('each site is verified by two outcomes and shows its calls', () => {
    expect(verifyChecks(records, NEW)).toEqual([]);
    for (const id of NEW) {
      const mine = records.filter((r) => r.id === id);
      expect(new Set(mine.map((r) => r.expected)).size).toBeGreaterThan(1);
    }
  });

  test('a header guard path is named by the counters that it moves', () => {
    const work = (check: string) => records.find((r) => r.check === `table-ops.${check}`)!.calls;
    expect(work('guard.wrapped-header').guardWrapped).toBe(1);
    expect(work('guard.columns-header').guardWrapped).toBeUndefined();
    expect(work('guard.plain-header').guardWrapped).toBeUndefined();
    // Only a changed header row reaches the full header check, and only on a plain or an
    // ambiguous list.
    expect(work('guard.columns-format').headerTablesChecked).toBe(1);
    expect(work('guard.wrapped-format').headerTablesChecked).toBeUndefined();
    expect(work('guard.columns-record').headerTablesChecked).toBeUndefined();
  });

  test('a seeded problem refuses only on the sheet of the op', () => {
    const result = (check: string) =>
      records.find((r) => r.check === `table-ops.${check}`)!.expected.split(';')[0];
    expect(result('list.rename-problem')).toContain('invalid-sheet');
    expect(result('list.rename-problem-elsewhere')).toBe(result('list.rename-clean'));
    expect(result('list.create-problem')).toContain('invalid-sheet');
    expect(result('list.create-problem-elsewhere')).toBe(result('list.create-clean'));
  });

  test('the earlier guard checks bind to the rows read, not to the wrapped list read', () => {
    for (const check of ['table-ops.guard.rows-same-text', 'table-ops.guard.rows-new-text']) {
      const ids = records.filter((r) => r.check === check).map((r) => r.id);
      expect(ids).toContain(GUARD_ROWS);
      expect(ids).not.toContain(GUARD_SITE);
    }
    for (const r of records.filter((x) => x.id === GUARD_SITE))
      expect(r.calls.guardWrapped).toBeGreaterThan(0);
  });

  test('the new checks are in the allowlist and bind to the inventory', async () => {
    const out = await runChecks(head, false);
    expect(out.errors).toEqual([]);
    for (const k of SITE_CASES)
      for (const id of k.ids)
        expect(out.records.some((r) => r.check === k.check && r.subject.id === id)).toBe(true);
  });
});

describe('seeded faults', () => {
  test('every seeded absence and wrong destination changes the outcome of its check', () => {
    const results = faultControls();
    expect(results.map((r) => r.control)).toEqual(FAULTS.map(([name]) => name));
    expect(results.filter((r) => !r.detected)).toEqual([]);
  });
});
