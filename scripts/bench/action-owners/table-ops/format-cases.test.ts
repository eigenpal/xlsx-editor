// Tests of the style and workbook read checks of the table ops (`format-cases.ts`): each site is in
// the inventory on the call path that its cases take, each is verified by two outcomes with its
// calls, the cases keep their exact work (cold and warm style caches, the header cells read up to
// a refusal), each seeded absence or wrong destination changes the outcome of its check, and the
// records and the inventory come from the files on disk with no git.

import { beforeAll, describe, expect, test } from 'bun:test';
import { join } from 'node:path';
import type { Inventory } from '../../action-inventory/index.ts';
import { CHECK_IDS, SOURCE_CASES } from './cases.ts';
import { runCases, verifyChecks, type CheckRecord } from './checks.ts';
import { diskFiles, diskInventory } from './disk-inventory.ts';
import { faultControls } from './faults.ts';
import { FORMAT_CASES, FORMAT_FAULTS } from './format-cases.ts';
import { runChecks } from './index.ts';
import { SITE_CASES } from './site-cases.ts';
import { SORT_CASES } from './sort-cases.ts';
import { FILTER_CASES } from './filter-cases.ts';
import { LIST_FILTER_CASES } from './worksheet-filter-cases.ts';
import { LIST_SORT_CASES } from './worksheet-sort-cases.ts';
import {
  APPLY_ONE_CREATE,
  BOOK_BLOCKER,
  FORMAT_BOOK,
  FORMAT_STYLES,
  SAME_AFTER_BOOK,
  SAME_AFTER_FORMAT,
  SAME_AFTER_STYLES,
  SAME_BEFORE_BOOK,
  SAME_BEFORE_FORMAT,
  SAME_BEFORE_STYLES,
  SHOWN_BOOK,
  SHOWN_STYLES,
  SHOWS_NUMBER_BOOK,
  SHOWS_NUMBER_STYLES,
  SHOWS_TEXT_BOOK,
  SHOWS_TEXT_STYLES,
  SITES,
  TEXT_NUMBER_BOOK,
  TEXT_NUMBER_STYLES,
  TEXT_SHARED_BOOK,
  TEXT_SHARED_STYLES,
  TEXT_STR_BOOK,
  TEXT_STR_STYLES,
} from './sites.ts';

const ROOT = join(import.meta.dir, '../../../..');
const SRC = 'packages/core/src/store/table-edit';
const APPLY = `${SRC}/apply.ts`;
const HEADERS = `${SRC}/validate-headers.ts`;
const FORMAT = `${HEADERS}#numberFormat`;
const SHOWN = [`${HEADERS}#shown`, `${HEADERS}#showsText`, FORMAT];

/** The 22 sites, with the helpers that the inventory follows from each to its read. */
const PATHS: readonly (readonly [string, readonly string[]])[] = [
  [APPLY_ONE_CREATE, [`${APPLY}#createTable`]],
  [BOOK_BLOCKER, []],
  [TEXT_SHARED_STYLES, SHOWN],
  [TEXT_STR_STYLES, SHOWN],
  [TEXT_NUMBER_STYLES, [`${HEADERS}#showsNumber`, FORMAT]],
  [TEXT_SHARED_BOOK, SHOWN],
  [TEXT_STR_BOOK, SHOWN],
  [TEXT_NUMBER_BOOK, [`${HEADERS}#showsNumber`, FORMAT]],
  [FORMAT_STYLES, []],
  [FORMAT_BOOK, []],
  [SAME_BEFORE_STYLES, [FORMAT]],
  [SAME_AFTER_STYLES, [FORMAT]],
  [SAME_AFTER_BOOK, []],
  [SAME_BEFORE_BOOK, []],
  [SAME_BEFORE_FORMAT, [FORMAT]],
  [SAME_AFTER_FORMAT, [FORMAT]],
  [SHOWN_STYLES, [`${HEADERS}#showsText`, FORMAT]],
  [SHOWN_BOOK, [`${HEADERS}#showsText`, FORMAT]],
  [SHOWS_NUMBER_STYLES, [FORMAT]],
  [SHOWS_NUMBER_BOOK, [FORMAT]],
  [SHOWS_TEXT_STYLES, [FORMAT]],
  [SHOWS_TEXT_BOOK, [FORMAT]],
];
const NEW = PATHS.map(([id]) => id);

let head: Inventory;
let records: CheckRecord[];

beforeAll(() => {
  head = diskInventory(ROOT);
  records = runCases(SOURCE_CASES);
});

const calls = (check: string) => records.find((r) => r.check === `table-ops.${check}`)!.calls;
const result = (check: string) =>
  records.find((r) => r.check === `table-ops.${check}`)!.expected.split(';')[0];

describe('style and workbook read sites', () => {
  test('the inventory of the files on disk is complete, with no git', () => {
    expect(head.complete).toBe(true);
    expect(Object.keys(diskFiles(ROOT)).some((p) => p.includes('__tests__'))).toBe(false);
  });

  test('each site is in the inventory on the call path that its cases take', () => {
    expect(new Set(NEW).size).toBe(22);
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

  test('the basic and site checks remain distinct from the format checks', () => {
    const groups = [
      SITE_CASES,
      FORMAT_CASES,
      SORT_CASES,
      FILTER_CASES,
      LIST_FILTER_CASES,
      LIST_SORT_CASES,
    ];
    expect(SOURCE_CASES.length - groups.flat().length).toBe(34);
    expect(SITE_CASES).toHaveLength(17);
    expect(FORMAT_CASES).toHaveLength(27);
    expect(new Set(CHECK_IDS).size).toBe(CHECK_IDS.length);
    for (const k of FORMAT_CASES) expect(k.check.startsWith('table-ops.')).toBe(true);
  });

  test('the new checks bind to the inventory', async () => {
    const out = await runChecks(head, false);
    expect(out.errors).toEqual([]);
    for (const k of FORMAT_CASES)
      for (const id of k.ids)
        expect(out.records.some((r) => r.check === k.check && r.subject.id === id)).toBe(true);
  });
});

describe('the measured work of the style reads', () => {
  test('a style sheet root reads its custom codes once: warm, then cold for a copy', () => {
    expect(calls('headers.styles-warm').formatCodesRead).toBe(2);
    expect(calls('headers.styles-cold').formatCodesRead).toBe(4);
    expect(calls('headers.styles-warm').headerCellsRead).toBe(6);
    expect(result('headers.styles-warm')).toBe(result('headers.styles-cold'));
  });

  test('a header read stops at the first refused cell, and a refused style sheet reads no code', () => {
    expect(calls('headers.number-general-replaced').headerCellsRead).toBe(1);
    expect(calls('headers.styles-ambiguous').headerCellsRead).toBe(1);
    expect(calls('headers.styles-ambiguous').formatCodesRead).toBeUndefined();
    expect(calls('headers.str-decorated').headerCellsRead).toBe(3);
  });

  test('the exact widths: 255 characters of a name and 11 of a number', () => {
    expect(result('headers.str-255')).toContain('"tables"');
    expect(result('headers.str-256')).toContain('table-headers-invalid');
    expect(result('headers.number-11')).toContain('"tables"');
    expect(result('headers.number-12')).toContain('table-headers-invalid');
  });

  test('the guard compares the header cells up to the first changed one', () => {
    expect(calls('same.general').guardHeaderCells).toBe(2);
    expect(calls('same.date').guardHeaderCells).toBe(1);
    expect(calls('same.date').headerTablesChecked).toBeUndefined();
  });

  test('a refused sheet list or sheet stops the op before its sheet index', () => {
    expect(calls('workbook.sheets-wrapped').referenceFormulas).toBeUndefined();
    expect(calls('create.unknown-sheet').sheetIndexBuilds).toBeUndefined();
    expect(calls('create.known-sheet').sheetIndexBuilds).toBeGreaterThan(0);
  });
});

describe('seeded faults of the style and workbook reads', () => {
  test('every control changes the outcome of its check, and none throws', () => {
    const results = faultControls();
    const names = FORMAT_FAULTS.map(([name]) => name);
    const mine = results.filter((r) => names.includes(r.control));
    expect(mine.map((r) => r.control)).toEqual(names);
    expect(mine.filter((r) => !r.detected)).toEqual([]);
  });

  test('a control is the same on each run', () => {
    for (const [, make] of FORMAT_FAULTS) expect(runCases([make()])).toEqual(runCases([make()]));
  });
});
