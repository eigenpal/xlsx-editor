// The table op checks: every covered site has verified cases with two outcomes, the sites are in
// the inventory with their kind, adapters and states, `runChecks` binds each record to the
// current fingerprint, and the verifier refuses missing or wrong observations. Each fault below
// is harness-only: it replaces one table check through `tableChecksTestHook` (which `runCases`
// restores), or gives a production function a package without one element, and the fixed
// expectation of the case fails.

import { beforeAll, describe, expect, test } from 'bun:test';
import { join } from 'node:path';
import { subjectsOf, type Inventory } from '../../action-inventory/index.ts';
import type { XlsxPackage } from '../../../../packages/core/src/store/package/package.ts';
import { withPart } from '../../../../packages/core/src/store/store/cells.ts';
import {
  tableChecks,
  tableChecksTestHook,
} from '../../../../packages/core/src/store/table-edit/checks.ts';
import type { TableChecks } from '../../../../packages/core/src/store/table-edit/table-op-types.ts';
import { CHECK_IDS, SOURCE_CASES, ops, sheetPart, type Mark, type OwnerCase } from './cases.ts';
import { runCases, verifyChecks, type CheckRecord } from './checks.ts';
import { diskInventory } from './disk-inventory.ts';
import { runChecks } from './index.ts';
import {
  EDIT_OLD,
  EMPTY_ROWS,
  GUARD_ROWS,
  LOCK_BOOK,
  LOCK_SHEET,
  MOVED,
  NAME,
  NAMES_SHEET,
  RANGE_SITE,
  REFS_BOOK,
  REFS_SHEET,
  RESOLVE,
  SITES,
  SORT_BOOK,
  SORT_KEYS,
  SORT_MOVE,
  SORT_SCAN,
  SORT_STRINGS,
  STAGE,
} from './sites.ts';

const ROOT = join(import.meta.dir, '../../../..');
/** The workbook part of each generated workbook. */
const WORKBOOK = '/xl/workbook.xml';
const IDS = Object.keys(SITES);

let head: Inventory;
let records: CheckRecord[];

beforeAll(() => {
  head = diskInventory(ROOT);
  records = runCases(SOURCE_CASES);
});

const caseOf = (check: string) => SOURCE_CASES.find((k) => k.check === check)!;
/** The records of `check` with its run replaced, one for each site of the case. */
const mutated = (check: string, run: OwnerCase['run']) => runCases([{ ...caseOf(check), run }]);
/** The records of `check`, run with some table checks replaced. */
const faulty = (check: string, fault: (real: TableChecks) => Partial<TableChecks>) =>
  mutated(check, (pkgs, call, mark) => {
    const real = tableChecks();
    tableChecksTestHook({ ...real, ...fault(real) });
    return caseOf(check).run(pkgs, call, mark);
  });
const notVerified = (site: string, check: string) =>
  `${SITES[site]!.label} table-ops.${check}: outcome is not verified`;

/** `pkg` with every `local` child of the root of `partName` left out, as a marked part. */
function without(pkg: XlsxPackage, partName: string, local: string, mark: Mark): XlsxPackage {
  const part = pkg.parts.get(partName)!;
  if (part.kind !== 'xml') throw new Error('the part is not XML');
  const root = {
    ...part.xml.root,
    children: part.xml.root.children.filter((n) => !(n.type === 'element' && n.local === local)),
  };
  if (root.children.length === part.xml.root.children.length) throw new Error('no such child');
  return withPart(pkg, mark({ ...part, xml: { ...part.xml, root } }, `book0:${partName}-${local}`));
}

describe('table op checks', () => {
  test('every site has verified checks with two outcomes and its calls', () => {
    expect(verifyChecks(records)).toEqual([]);
    for (const id of IDS) expect(records.some((r) => r.id === id)).toBe(true);
    expect(records.every((r) => r.actual === r.expected)).toBe(true);
  });

  test('each new op has an applied case and a refused case', () => {
    const result = (check: string) => caseOf(`table-ops.${check}`).expected.result as object;
    for (const op of [
      'create',
      'rename',
      'append',
      'resize',
      'rename-column',
      'convert',
      'delete',
      'sort',
    ]) {
      const mine = CHECK_IDS.filter((k) => k.startsWith(`table-ops.${op}.`));
      expect(mine.some((k) => 'tables' in (caseOf(k).expected.result as object))).toBe(true);
      expect(mine.some((k) => 'refused' in (caseOf(k).expected.result as object))).toBe(true);
    }
    expect(result('delete.unconfirmed')).toEqual({
      refused: 'table-destructive',
      subject: 'Rates',
    });
    expect(result('lock.table-op')).toEqual({ refused: 'locked', subject: null });
  });

  test('the measured work of the paired cases', () => {
    const calls = (check: string) => records.find((r) => r.check === `table-ops.${check}`)!.calls;
    // A refused op runs no table op when the sheet is protected.
    expect(calls('lock.table-op').tableOps ?? 0).toBe(0);
    // A record edit reaches the guard, but no header check.
    expect(calls('stage.record-edit')).toMatchObject({ guardSheets: 1, guardTables: 2 });
    expect(calls('stage.record-edit').headerTablesChecked ?? 0).toBe(0);
    // A refusal at a stored table formula visits no cell.
    expect(calls('rename.table-formula').referenceCellsVisited ?? 0).toBe(0);
    expect(calls('rename.cell-formula').referenceCellsVisited).toBe(30);
  });

  test('the sites are in the inventory with their kind, adapters and states', () => {
    const subjects = subjectsOf(head);
    for (const id of IDS) {
      const s = subjects.get(id);
      expect(s).toBeDefined();
      expect(s!.kind).toBe(SITES[id]!.kind);
      expect([...s!.adapters]).toEqual([...SITES[id]!.adapters]);
      expect([...s!.states]).toEqual([...SITES[id]!.states]);
    }
  });

  test('only the second sheet index read of sortRecords goes through moved', () => {
    const direct = [SORT_BOOK, SORT_KEYS, SORT_STRINGS, SORT_SCAN, MOVED];
    for (const id of direct) expect(head.consumers.find((c) => c.id === id)?.via).toEqual([]);
    expect(head.consumers.find((c) => c.id === SORT_MOVE)?.via).toEqual([
      'packages/core/src/store/table-edit/sort.ts#moved',
    ]);
  });

  test('the records are the same on each run, and every check is in the allowlist', () => {
    expect(runCases(SOURCE_CASES)).toEqual(records);
    expect(new Set(records.map((r) => r.check))).toEqual(new Set(CHECK_IDS));
    expect(new Set(CHECK_IDS).size).toBe(CHECK_IDS.length);
    for (const k of CHECK_IDS) expect(k.startsWith('table-ops.')).toBe(true);
  });

  test('no case leaves the checks of the store replaced', () => {
    const real = tableChecks();
    faulty('table-ops.create.name-taken', () => ({ tableNameRejection: () => undefined }));
    expect(tableChecks()).toBe(real);
  });
});

describe('runChecks', () => {
  test('binds every record to the current fingerprint, with digest outcome codes', async () => {
    const out = await runChecks(head, false);
    expect(out.errors).toEqual([]);
    expect(out.records).toHaveLength(records.length);
    const subjects = subjectsOf(head);
    for (const r of out.records) {
      const s = subjects.get(r.subject.id)!;
      expect(r.subject.kind).toBe(s.kind);
      expect(r.fingerprint).toBe(s.fingerprint);
      expect(r.adapter).toBe('core');
      expect(r.actual).toBe(r.expected);
      expect(r.expected).toMatch(/^v-[0-9a-f]{40}$/);
    }
    expect((await runChecks(head, true)).records).toEqual(out.records);
  });

  test('a site that the inventory does not list is an error that names no path', async () => {
    const drop = { ...head, consumers: head.consumers.filter((c) => c.id !== STAGE) };
    const out = await runChecks(drop, false);
    expect(out.errors).toEqual(['table-ops.site.stage: the inventory does not list the site']);
    expect(out.records.some((r) => r.subject.id === STAGE)).toBe(false);
  });

  test('a site with other states is an error', async () => {
    const other = {
      ...head,
      consumers: head.consumers.map((c) =>
        c.id === STAGE ? { ...c, states: ['active', 'disposed'] as const } : c
      ),
    };
    expect((await runChecks(other, false)).errors).toEqual([
      'table-ops.site.stage: the inventory lists another kind, adapters or states',
    ]);
  });
});

describe('a behavioral fault fails its case', () => {
  test('a name check that misses a table name in another case', () => {
    const rs = faulty('table-ops.create.name-taken', () => ({
      tableNameRejection: () => undefined,
    }));
    const r = rs.find((x) => x.id === NAME)!;
    expect(r.actual).not.toBe(r.expected);
    expect(verifyChecks(rs, [NAME])).toContain(notVerified(NAME, 'create.name-taken'));
  });

  test('a range check that ignores the other tables', () => {
    const rs = faulty('table-ops.create.overlap', () => ({ tableRangeRejection: () => undefined }));
    const r = rs.find((x) => x.id === RANGE_SITE)!;
    expect(r.actual).not.toBe(r.expected);
    expect(verifyChecks(rs, [RANGE_SITE])).toContain(notVerified(RANGE_SITE, 'create.overlap'));
  });

  test('an append that does not read the new rows', () => {
    const rs = faulty('table-ops.append.occupied', () => ({ emptyRowsRejection: () => undefined }));
    const r = rs.find((x) => x.id === EMPTY_ROWS)!;
    expect(r.actual).not.toBe(r.expected);
    expect(verifyChecks(rs, [EMPTY_ROWS])).toContain(notVerified(EMPTY_ROWS, 'append.occupied'));
  });

  test('a header read that reads each header cell twice', () => {
    const rs = faulty('table-ops.create.applied', (real) => ({
      headerNames: (...args) => {
        real.headerNames(...args);
        return real.headerNames(...args);
      },
    }));
    const r = rs.find((x) => x.id === NAMES_SHEET)!;
    // The result is the same; only the pinned work shows the fault.
    expect(r.actual).not.toBe(r.expected);
    expect(r.actual).toContain('headerCellsRead=6');
    expect(verifyChecks(rs, [NAMES_SHEET])).toContain(notVerified(NAMES_SHEET, 'create.applied'));
  });

  test('a resolve that gives the first table for an unknown name', () => {
    const rs = faulty('table-ops.rename.unknown-table', (real) => ({
      resolveTable: (pkg, sheet) => real.resolveTable(pkg, sheet, 'Rates'),
    }));
    const r = rs.find((x) => x.id === RESOLVE)!;
    expect(r.actual).not.toBe(r.expected);
    expect(verifyChecks(rs, [RESOLVE])).toContain(notVerified(RESOLVE, 'rename.unknown-table'));
  });

  test('a rename that does not read the stored table formulas', () => {
    const rs = faulty('table-ops.rename.table-formula', () => ({
      tableReferenceRejection: () => undefined,
    }));
    const r = rs.find((x) => x.id === REFS_BOOK)!;
    expect(r.actual).not.toBe(r.expected);
    expect(verifyChecks(rs, [REFS_BOOK])).toContain(notVerified(REFS_BOOK, 'rename.table-formula'));
  });

  test('a rename that does not read the cell formulas', () => {
    const rs = faulty('table-ops.rename.cell-formula', (real) => ({
      // The fault: the scan stops before the sheets, as a scan of the stored formulas only.
      tableReferenceRejection: (pkg, t, change) => {
        const found = real.tableReferenceRejection(pkg, t, change);
        return found?.subject?.includes('!') ? undefined : found;
      },
    }));
    const r = rs.find((x) => x.id === REFS_SHEET)!;
    expect(r.actual).not.toBe(r.expected);
    expect(verifyChecks(rs, [REFS_SHEET])).toContain(
      notVerified(REFS_SHEET, 'rename.cell-formula')
    );
  });

  test('a transaction guard that misses a changed header', () => {
    const rs = faulty('table-ops.stage.header-edit', () => ({
      headerEditRejection: () => undefined,
    }));
    const r = rs.find((x) => x.id === STAGE)!;
    expect(r.actual).not.toBe(r.expected);
    expect(verifyChecks(rs, [STAGE, EDIT_OLD])).toEqual(
      expect.arrayContaining([
        notVerified(STAGE, 'stage.header-edit'),
        notVerified(EDIT_OLD, 'stage.header-edit'),
      ])
    );
  });

  test('a guard that compares the header rows twice', () => {
    const rs = faulty('table-ops.guard.rows-new-text', (real) => ({
      headerEditRejection: (...args) => {
        real.headerEditRejection(...args);
        return real.headerEditRejection(...args);
      },
    }));
    const r = rs.find((x) => x.id === GUARD_ROWS)!;
    expect(r.actual).not.toBe(r.expected);
    expect(verifyChecks(rs, [GUARD_ROWS])).toContain(
      notVerified(GUARD_ROWS, 'guard.rows-new-text')
    );
  });

  test('a table op that does not read the sheet protection', () => {
    const rs = mutated('table-ops.lock.table-op', ([pkg], call, mark) =>
      ops(
        without(pkg!, sheetPart(pkg!, 'Items'), 'sheetProtection', mark),
        call,
        [{ op: 'renameTable', sheet: 'Items', table: 'Rates', name: 'Prices' }],
        'Items'
      )
    );
    const r = rs.find((x) => x.id === LOCK_SHEET)!;
    expect(r.actual).not.toBe(r.expected);
    expect(verifyChecks(rs, [LOCK_SHEET])).toContain(notVerified(LOCK_SHEET, 'lock.table-op'));
  });

  test('a sheet op that does not read the workbook protection', () => {
    const rs = mutated('table-ops.lock.workbook', ([pkg], call, mark) =>
      ops(
        without(pkg!, WORKBOOK, 'workbookProtection', mark),
        call,
        [{ op: 'addSheet', name: 'New', index: 2 }],
        'Items'
      )
    );
    const r = rs.find((x) => x.id === LOCK_BOOK)!;
    expect(r.actual).not.toBe(r.expected);
    expect(verifyChecks(rs, [LOCK_BOOK])).toContain(notVerified(LOCK_BOOK, 'lock.workbook'));
  });
});

describe('the verifier refuses', () => {
  test('a record without a required call', () => {
    const r = records.find((x) => x.id === STAGE)!;
    const calls = { ...r.calls };
    delete calls.touchedPartChecks;
    const others = records.filter((x) => x.id === STAGE && x !== r);
    expect(verifyChecks([{ ...r, calls }, ...others], [STAGE])).toEqual([
      `table-ops.site.stage ${r.check}: no call of touchedPartChecks`,
    ]);
  });

  test('a site with one outcome only', () => {
    const r = records.find((x) => x.id === LOCK_BOOK)!;
    expect(verifyChecks([r], [LOCK_BOOK])).toEqual([
      'table-ops.site.lock-workbook: no fault control with another outcome',
    ]);
  });

  test('a site without a record, a duplicate record and an unknown check', () => {
    const r = records.find((x) => x.id === LOCK_BOOK)!;
    expect(verifyChecks([], [LOCK_BOOK])).toEqual([
      'table-ops.site.lock-workbook: no record',
      'table-ops.site.lock-workbook: no fault control with another outcome',
    ]);
    expect(verifyChecks([r, r], [])).toEqual([
      `table-ops.site.lock-workbook ${r.check}: duplicate record`,
    ]);
    expect(verifyChecks([{ ...r, check: 'table-ops.other' }], [])).toEqual([
      'table-ops.site.lock-workbook: check is not in the allowlist',
    ]);
  });
});
