// Tests of the checks of the replaced formula notice (`index.ts`): the listed sites against the
// inventory of the working tree, the cases on the real module, and the fault controls.

import { beforeAll, expect, test } from 'bun:test';
import { resolve } from 'node:path';
import {
  cellKey,
  sheetIndex,
  workbookIndex,
  xmlPartOf,
} from '../../../../packages/core/src/store/index.ts';
import type { Inventory } from '../../action-inventory/index.ts';
import { diskInventory } from '../table-ops/disk-inventory.ts';
import { CASES, observe, runChecks, SITES } from './index.ts';

let head: Inventory;
beforeAll(() => {
  head = diskInventory(resolve(import.meta.dir, '../../../..'));
}, 60_000);

test('each case reads only the cells that it needs and gives the answer of the workbook', () => {
  for (const k of CASES) expect([k.check, observe(k)]).toEqual([k.check, k.want]);
});

test('each site has two cases with different outcomes', () => {
  const { records, errors } = runChecks(head, false);
  expect(errors).toEqual([]);
  for (const id of SITES) {
    const own = records.filter((r) => r.subject.id === id);
    expect(own.every((r) => r.actual === r.expected)).toBe(true);
    expect(new Set(own.map((r) => r.actual)).size).toBeGreaterThan(1);
  }
});

test('a missing or a new site gives an error and no record', () => {
  const without = { ...head, consumers: head.consumers.filter((c) => c.id !== SITES[0]) };
  expect(runChecks(without, false)).toMatchObject({ records: [], errors: [expect.any(String)] });
  const site = head.consumers.find((c) => c.id === SITES[0])!;
  const more = { ...head, consumers: [...head.consumers, { ...site, id: `${site.id}9` }] };
  expect(runChecks(more, false)).toMatchObject({
    records: [],
    errors: ['formula-replacement: a site has no check'],
  });
});

test('a change that nothing follows, and a scan of the column, fail each positive case', () => {
  expect(runChecks(head, false, () => {}).errors).toHaveLength(CASES.length);
  const scanned = runChecks(head, false, (before) => {
    const part = xmlPartOf(before, workbookIndex(before)!.sheets[0]!.partName)!;
    for (let row = 1; row < 5; row += 1) sheetIndex(part).cells.get(cellKey(row, 3));
  });
  expect(scanned.errors).toHaveLength(CASES.length);
});
