// Tests of the checks of the confirmed cells (`index.ts`): the listed sites against the inventory
// of the working tree, the cases on the real module, and the fault controls.

import { beforeAll, expect, test } from 'bun:test';
import { resolve } from 'node:path';
import { confirmedCells } from '../../../../packages/core/src/editor/confirmed-cells.ts';
import {
  cellKey,
  readXlsx,
  sheetIndex,
  workbookIndex,
  xmlPartOf,
  type XlsxPackage,
} from '../../../../packages/core/src/store/index.ts';
import type { Inventory } from '../../action-inventory/index.ts';
import { diskInventory } from '../table-ops/disk-inventory.ts';
import { bytes, CASES } from './cases.ts';
import { observe, runChecks, SITES, type Confirmed } from './index.ts';

let head: Inventory;
beforeAll(() => {
  head = diskInventory(resolve(import.meta.dir, '../../../..'));
}, 60_000);

const caseOf = (name: string) => CASES.find((k) => k.check === `confirmed-cells.${name}`)!;

/** The cases that fail with `run` in place of the module. */
const failed = (run: Confirmed) => {
  const { errors } = runChecks(head, false, run);
  return CASES.filter((k) => errors.includes(`${k.check}: another outcome`)).map((k) =>
    k.check.slice('confirmed-cells.'.length)
  );
};

const cellsOf = (pkg: XlsxPackage, sheet: string) => {
  const entry = workbookIndex(pkg)!.sheets.find((s) => s.name === sheet);
  return entry && sheetIndex(xmlPartOf(pkg, entry.partName)!).cells;
};

test('each case gives the answer of the workbook and reads only what it needs', () => {
  for (const k of CASES) expect([k.check, observe(k)]).toEqual([k.check, k.want]);
});

test('each site has cases with different outcomes', () => {
  const { records, errors } = runChecks(head, false);
  expect(errors).toEqual([]);
  expect(SITES.map((id) => records.filter((r) => r.subject.id === id).length)).toEqual([13, 6, 5]);
  for (const id of SITES) {
    const own = records.filter((r) => r.subject.id === id);
    expect(own.every((r) => r.actual === r.expected)).toBe(true);
    expect(new Set(own.map((r) => r.actual)).size).toBeGreaterThan(1);
  }
});

test('a missing or a new site gives an error and no record', () => {
  for (const id of SITES) {
    const without = { ...head, consumers: head.consumers.filter((c) => c.id !== id) };
    expect(runChecks(without, false)).toMatchObject({ records: [], errors: [expect.any(String)] });
  }
  const site = head.consumers.find((c) => c.id === SITES[0])!;
  const more = { ...head, consumers: [...head.consumers, { ...site, id: `${site.id}9` }] };
  expect(runChecks(more, false)).toMatchObject({
    records: [],
    errors: ['confirmed-cells: a site has no check'],
  });
});

test('a module that reads nothing fails each case that needs a read', () => {
  // An empty range and a sheet that does not exist need no read of a cell.
  const idle = ['holds.unknown-sheet', 'filled.gap', 'filled.unknown-sheet'];
  const rest = CASES.map((k) => k.check.slice('confirmed-cells.'.length));
  expect(failed(() => ({ holds: () => false, filled: () => [] }))).toEqual(
    rest.filter((name) => !idle.includes(name))
  );
});

test('a read of the first sheet for each name fails the cases of the other names', () => {
  const first: Confirmed = (pkg) => {
    const { holds, filled } = confirmedCells(pkg);
    const { name } = workbookIndex(pkg)!.sheets[0]!;
    return {
      holds: (_, key, input) => holds(name, key, input),
      filled: (_, box) => filled(name, box),
    };
  };
  expect(failed(first)).toEqual([
    'holds.second-sheet',
    'holds.unknown-sheet',
    'filled.second-sheet',
    'filled.unknown-sheet',
  ]);
});

test('a read of the workbook before an edit gives the old answers and fails', () => {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error('the workbook does not open');
  const old: Confirmed = () => confirmedCells(read.pkg);
  expect(observe(caseOf('holds.after-edit'), old)?.answer).toEqual([false, true]);
  expect(observe(caseOf('filled.after-edit'), old)?.answer).toEqual(['B40']);
  expect(failed(old)).toEqual(expect.arrayContaining(['holds.after-edit', 'filled.after-edit']));
});

test('a scan of the sheet fails with equal answers', () => {
  const scan: Confirmed = (pkg) => {
    const real = confirmedCells(pkg);
    const all = (sheet: string) => {
      for (const entry of cellsOf(pkg, sheet)?.values() ?? []) void entry.el;
    };
    return {
      holds: (sheet, key, input) => (all(sheet), real.holds(sheet, key, input)),
      filled: (sheet, box) => (all(sheet), real.filled(sheet, box)),
    };
  };
  const names = ['holds.equal', 'filled.block', 'filled.gap'];
  expect(failed(scan)).toEqual(expect.arrayContaining(names));
  for (const name of names) {
    const seen = observe(caseOf(name), scan)!;
    expect(seen.answer).toEqual(caseOf(name).want.answer);
    expect(seen.rows).toHaveLength(4);
  }
});

test('a lookup of each address of a range fails with an equal answer', () => {
  const probe: Confirmed = (pkg) => {
    const real = confirmedCells(pkg);
    return {
      holds: real.holds,
      filled(sheet, box) {
        const [top, left, bottom, right] = box;
        for (let r = top; r <= bottom; r += 1)
          for (let col = left; col <= right; col += 1) cellsOf(pkg, sheet)?.get(cellKey(r, col));
        return real.filled(sheet, box);
      },
    };
  };
  const { want } = caseOf('filled.block');
  const seen = observe(caseOf('filled.block'), probe)!;
  expect(seen.answer).toEqual(want.answer);
  expect(seen.rows).toEqual([...want.rows]);
  // The 40 rows and 2 columns of B2:C41.
  expect(seen.lookups).toHaveLength(80);
});
