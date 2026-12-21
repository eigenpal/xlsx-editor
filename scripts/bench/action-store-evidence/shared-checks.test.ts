// Run the checks against the actual readers and inject faults into fresh synthetic inputs.
// A stale index can have the correct number of cells. Check their identities and results too.
import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { buildXlsx } from '../../fixtures/builder.ts';
import { readXlsx, type XlsxPackage } from '../../../packages/core/src/store/package/package.ts';
import { saveXlsx } from '../../../packages/core/src/store/package-write/save.ts';
import { attr, child, textOf } from '../../../packages/core/src/store/package/query.ts';
import { clearRangeBlocker } from '../../../packages/core/src/store/store/clear-range.ts';
import { WorkbookDocumentStore } from '../../../packages/core/src/store/store/document-store.ts';
import {
  sharedFormulaText,
  unshareBlocker,
} from '../../../packages/core/src/store/store/shared-formulas.ts';
import { cellKey, sheetIndex } from '../../../packages/core/src/store/workbook/sheet-index.ts';
import {
  styleLists,
  workbookIndex,
} from '../../../packages/core/src/store/workbook/workbook-index.ts';
import { buildInventory, memoryTree } from '../action-inventory/index.ts';
import { COPY_CASES, COPY_CONSUMERS, copyRun, INSERT } from './copy-checks.ts';
import { sheetXml, type StoreCase } from './kit.ts';
import {
  BLOCKER,
  GROUPS,
  MASTERS,
  SHARED_CASES,
  SHARED_CONSUMERS,
  TEXT,
  sharedBook,
} from './shared-checks.ts';
import { STORE_CASES, storeChecks, verifyStoreChecks } from './store-checks.ts';

const cases = [...SHARED_CASES, ...COPY_CASES];
const ids = Object.keys({ ...SHARED_CONSUMERS, ...COPY_CONSUMERS });
const get = (name: string) => cases.find((k) => k.check === 'store.shared.' + name)!;

function open(bytes: Uint8Array) {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error('test workbook failed to open');
  return read.pkg;
}

describe('shared formula readers', () => {
  test('the inventory follows the master check and the display read to the same group map', () => {
    const paths = [
      'store/index.ts',
      'store/workbook/sheet-index.ts',
      'store/workbook/workbook-index.ts',
      'store/store/shared-formulas.ts',
      'editor/clipboard.ts',
    ].map((p) => 'packages/core/src/' + p);
    const files = Object.fromEntries(
      paths.map((p) => [p, readFileSync(join(import.meta.dir, '../../..', p), 'utf8')])
    );
    const head = buildInventory(memoryTree('readers', files));
    const via = (id: string) => head.consumers.find((c) => c.id === id)?.via;
    const shared = 'packages/core/src/store/store/shared-formulas.ts#';
    expect(via(GROUPS)).toEqual([]);
    expect(via(TEXT)).toEqual([shared + 'sharedGroups']);
    expect(via(MASTERS)).toEqual([shared + 'sharedGroups']);
    expect(via(BLOCKER)).toEqual([shared + 'readMasters', shared + 'sharedGroups']);
    for (const id of Object.keys(COPY_CONSUMERS)) expect(via(id)).toEqual([]);
  });

  test('the registered cases cover six reads with distinct answers and inputs', () => {
    const records = storeChecks(STORE_CASES.filter((k) => cases.includes(k)));
    expect(ids).toHaveLength(6);
    expect(verifyStoreChecks(records, ids)).toEqual([]);
    expect(records).toEqual(storeChecks(cases));
    for (const id of ids) {
      const mine = records.filter((r) => r.id === id);
      expect(new Set(mine.map((r) => r.actual.split(';')[0])).size).toBeGreaterThan(1);
      expect(new Set(mine.map((r) => r.inputDigest)).size).toBe(mine.length);
    }
  });
});

// Count actual visits to the cell iterator of this isolated index. A repeated group scan
// need not build the index again, so the index build counter alone cannot detect it.
function observeValues<T>(pkg: XlsxPackage, read: (visits: () => number) => T, source = pkg): T {
  const cells = sheetIndex(sheetXml(pkg)).cells;
  const from = sheetIndex(sheetXml(source)).cells;
  const values = from.values.bind(from);
  let visits = 0;
  Object.defineProperty(cells, 'values', {
    configurable: true,
    *value() {
      for (const entry of values()) {
        visits++;
        yield entry;
      }
    },
  });
  try {
    return read(() => visits);
  } finally {
    Reflect.deleteProperty(cells, 'values');
  }
}

function sequence(pkg: XlsxPackage, row: number) {
  const part = sheetXml(pkg);
  const cells = sheetIndex(part).cells;
  const master = cells.get(cellKey(row, 2))!;
  const member = cells.get(cellKey(row, 3))!;
  const formula = child(master.el, 'x:f');
  return observeValues(pkg, (visits) => {
    const first = sharedFormulaText(part, member);
    const cold = visits();
    const why = unshareBlocker(part, 'S', [master]);
    const next = sharedFormulaText(part, member);
    return {
      master: [attr(formula, 'ref'), attr(formula, 'si'), textOf(formula)],
      child: [attr(child(member.el, 'x:f'), 'si'), first, next],
      other: sharedFormulaText(part, cells.get(cellKey(row, 5))!),
      blocked: why?.code,
      visits: [cold, visits() - cold],
    };
  });
}

test('one scan serves both groups and the master check until the worksheet changes', () => {
  const store = new WorkbookDocumentStore(open(buildXlsx(sharedBook())));
  const before = {
    master: ['C1:D1', '7', '_x0041_1&"_x005F_x0041_"'],
    child: ['07', 'B1&"_x005F_x0041_"', 'B1&"_x005F_x0041_"'],
    other: 'B$1+1',
    blocked: undefined,
    visits: [6, 0],
  };
  const after = {
    master: ['C2:D2', '7', 'A2&"_x005F_x0041_"'],
    child: ['07', 'B2&"_x005F_x0041_"', 'B2&"_x005F_x0041_"'],
    other: 'B$2+1',
    blocked: undefined,
    visits: [6, 0],
  };
  const original = sheetXml(store.package);
  expect(sequence(store.package, 0)).toEqual(before);
  expect(sequence(store.package, 0)).toEqual({ ...before, visits: [0, 0] });
  expect(store.transact([INSERT]).ok).toBe(true);
  const moved = sheetXml(store.package);
  expect(moved).not.toBe(original);
  expect(sequence(store.package, 1)).toEqual(after);
  expect(sequence(store.package, 1)).toEqual({ ...after, visits: [0, 0] });
  expect(sequence(open(saveXlsx(store.package)), 1)).toEqual(after);
  expect(store.undo().ok).toBe(true);
  expect(sheetXml(store.package)).toBe(original);
  expect(sequence(store.package, 0)).toEqual({ ...before, visits: [0, 0] });
  expect(store.redo().ok).toBe(true);
  expect(sheetXml(store.package)).toBe(moved);
  expect(sequence(store.package, 1)).toEqual({ ...after, visits: [0, 0] });
});

// The injected fault must give a wrong answer even when its work stays the same.
function rejects(k: StoreCase, run: StoreCase['run']) {
  const records = storeChecks([{ ...k, run }]);
  const problems = verifyStoreChecks(records, k.ids);
  for (const r of records) {
    expect(r.actual).not.toBe('error');
    expect(r.actual.split(';')[0]).not.toBe(r.expected.split(';')[0]);
    expect(problems).toContain(`${r.id} ${r.check}: outcome is not verified`);
  }
  return records[0]!;
}

describe('fault controls', () => {
  test('a repeated cold scan costs six extra visits even when the answer stays correct', () => {
    const bytes = buildXlsx(sharedBook());
    const pkg = open(bytes);
    const first = sequence(pkg, 0);
    const warm = sequence(pkg, 0);
    const rebuilt = sequence(open(bytes), 0);
    expect(first.visits).toEqual([6, 0]);
    expect(warm.visits).toEqual([0, 0]);
    expect(rebuilt).toEqual(first);
    expect(rebuilt).not.toEqual(warm);
  });

  test.each(['display.duplicate', 'clear.duplicate'])(
    '%s rejects an earlier group map of the same size',
    (name) => {
      const k = get(name);
      const earlier = open(buildXlsx(sharedBook()));
      expect(sequence(earlier, 0).visits).toEqual([6, 0]);
      const observed = rejects(k, (pkgs, call) => {
        // Read the other clear checks on the current part before substituting the group scan.
        if (name === 'clear.duplicate') clearRangeBlocker(sheetXml(pkgs[0]!), 'S', [0, 0, 0, 0]);
        return observeValues(pkgs[0]!, () => k.run(pkgs, call), earlier);
      });
      const good = storeChecks([k])[0]!;
      expect(observed.calls).toEqual(good.calls);
      expect(observed.inputDigest).toBe(good.inputDigest);
      expect(observed.actual).toBe(
        storeChecks([get(name === 'display.duplicate' ? 'display.child' : 'clear.master')])[0]!
          .actual
      );
    }
  );

  test('copying the master in place of its child gives the same formula but the wrong shown value', () => {
    const r = rejects(get('copy.child'), copyRun(2));
    expect(r.actual).toBe(storeChecks([get('copy.master')])[0]!.actual);
  });

  test('a stale format count drops the destination format even when the copied text is correct', () => {
    const earlier = open(buildXlsx(sharedBook('missing-format')));
    const stale = styleLists(earlier, workbookIndex(earlier)!).cellXfs;
    const k = get('copy.child');
    const r = rejects(k, (pkgs, call) => {
      const lists = styleLists(pkgs[0]!, workbookIndex(pkgs[0]!)!);
      const current = Object.getOwnPropertyDescriptor(lists, 'cellXfs')!;
      // Only the first read in #copy uses the old list. The display and paste see correct formats.
      Object.defineProperty(lists, 'cellXfs', {
        configurable: true,
        get() {
          Object.defineProperty(lists, 'cellXfs', current);
          return stale;
        },
      });
      try {
        return k.run(pkgs, call);
      } finally {
        Object.defineProperty(lists, 'cellXfs', current);
      }
    });
    expect(r.actual).toContain('["8.00","ok",1,false');
    expect(r.actual).toContain('null,null,"0",""');
  });

  test('a copy kept across a reference change writes a stale formula', () => {
    class MissedEdit extends WorkbookDocumentStore {
      override referenceEdits() {
        return 0;
      }
    }
    const r = rejects(get('copy.expired'), copyRun(3, INSERT, MissedEdit));
    expect(r.actual).toContain('["8.00","ok",2,false');
  });
});
