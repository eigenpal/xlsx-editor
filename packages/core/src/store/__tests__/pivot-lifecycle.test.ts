// The report preview across save, reopen, undo, recovery, and disposal (change
// `workbook-pivot-tables`, task 1.4; design, "Standalone and connected saves"). The save copy of
// the store (`WorkbookDocumentStore.saveCopy`) writes `@invalid` on the cache of an edited source
// (ECMA-376 Part 1, 18.10.1.67), so a reopened copy is `stale` with no opened package. A package
// saved without the store holds no such evidence: its reopen is `unverified`, never current, and
// the staleness of the session survives only when the host passes the package that the session
// first opened.

import { beforeEach, describe, expect, test } from 'bun:test';
import { readZip } from '@eigenpal/ooxml-core';
import { buildPivotWorkbook } from '../../../../../scripts/fixtures/pivot-report-cases.ts';
import {
  readXlsx,
  saveXlsx,
  WorkbookDocumentStore,
  type WorkbookOp,
  type XlsxPackage,
} from '../index.ts';
import { pivotTablePreview } from '../pivot/pivot-preview.ts';
import { readPivotCacheRecords } from '../pivot/pivot-records.ts';
import { pivotWorkTestRecorder } from '../pivot/pivot-work.ts';
import { sheetIndexTestRecorder } from '../workbook/sheet-index.ts';

const work = pivotWorkTestRecorder();
beforeEach(() => work.reset());

function open(bytes: Uint8Array): XlsxPackage {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error(read.error.reason);
  return read.pkg;
}

const num = (sheet: string, ref: string, value: number): WorkbookOp => ({
  op: 'setCellValue',
  sheet,
  ref,
  value: { type: 'number', value },
});

const states = (pkg: XlsxPackage, opened?: XlsxPackage) =>
  pivotTablePreview(pkg, opened ? { opened } : {}).tables.map((t) => [t.name, t.state, t.stale]);

const pivotEntries = (bytes: Uint8Array) => {
  const zip = readZip(bytes);
  if (!zip.ok) throw new Error(zip.reason);
  return [...zip.entries].filter(([name]) => /pivot/.test(name));
};

describe('source edit, save, and reopen', () => {
  test('a reopened store save is stale; a save of the package alone is unverified', () => {
    const original = buildPivotWorkbook();
    const store = new WorkbookDocumentStore(open(original));
    const opened = store.package;
    expect(store.transact([num('Data', 'C2', 25)]).ok).toBe(true);
    expect(states(store.package, opened)).toEqual([
      ['Sales', 'stale', ['source-edited']],
      ['Filtered', 'stale', ['source-edited']],
    ]);
    // The save copy flags the shared cache, so the reopened copy is stale by itself.
    expect(states(open(saveXlsx(store.saveCopy())))).toEqual([
      ['Sales', 'stale', ['cache-invalid']],
      ['Filtered', 'stale', ['cache-invalid']],
    ]);
    const saved = saveXlsx(store.package);
    // The live package holds no flag: a save of it alone keeps every pivot part.
    expect(pivotEntries(saved)).toEqual(pivotEntries(original));
    const reopened = open(saved);
    // The reopened copy alone holds no evidence of the edit, and no evidence of a refresh.
    expect(states(reopened)).toEqual([
      ['Sales', 'unverified', []],
      ['Filtered', 'unverified', []],
    ]);
    // A host that recovers the session passes its first package: the comparison reads the cell
    // content of the reparsed parts, so the staleness survives the reopen.
    expect(states(reopened, opened)).toEqual([
      ['Sales', 'stale', ['source-edited']],
      ['Filtered', 'stale', ['source-edited']],
    ]);
    // A save with no edit reparses every part, and the content comparison finds no change.
    expect(states(open(saveXlsx(opened)), opened)).toEqual([
      ['Sales', 'unverified', []],
      ['Filtered', 'unverified', []],
    ]);
  });

  test('undo before the save leaves a reopened copy as it was opened', () => {
    const store = new WorkbookDocumentStore(open(buildPivotWorkbook()));
    const opened = store.package;
    store.transact([num('Data', 'C2', 25)]);
    expect(store.undo().ok).toBe(true);
    expect(states(open(saveXlsx(store.saveCopy())), opened)[0]).toEqual([
      'Sales',
      'unverified',
      [],
    ]);
    expect(store.redo().ok).toBe(true);
    expect(states(open(saveXlsx(store.saveCopy())), opened)[0]).toEqual([
      'Sales',
      'stale',
      ['cache-invalid', 'source-edited'],
    ]);
  });
});

describe('recovery and warm work', () => {
  test('a refused edit keeps the package, and the preview is the same result at no cost', () => {
    const store = new WorkbookDocumentStore(open(buildPivotWorkbook()));
    const opened = store.package;
    const first = pivotTablePreview(store.package, { opened });
    work.reset();
    const refused = store.transact([{ op: 'insertRows', sheet: 'Data', start: 1, count: 1 }]);
    expect(refused.ok).toBe(false);
    expect(store.package).toBe(opened);
    expect(pivotTablePreview(store.package, { opened })).toBe(first);
    expect(Object.values(work.snapshot()).every((n) => n === 0)).toBe(true);
  });

  test('large unrelated records add no preview work, cold or warm', () => {
    const many = '<r><x v="0"/><x v="1"/><n v="5"/></r>'.repeat(5_000);
    // The eviction count depends on what earlier tests left in the bounded caches, not on the
    // records, so it is left out of the comparison.
    const counts = (bytes: Uint8Array) => {
      const pkg = open(bytes);
      work.reset();
      pivotTablePreview(pkg);
      const { cacheEvictions: _evictions, ...rest } = work.snapshot();
      return rest;
    };
    const small = counts(buildPivotWorkbook());
    const large = counts(buildPivotWorkbook({ cache: { recordsXml: many } }));
    expect(large).toEqual(small);
    expect(large).toMatchObject({ tablePartsRead: 2, cachePartsRead: 1, recordsPartsRead: 0 });
  });

  test('an edit outside every report reads no part and no output again', () => {
    const many = '<r><x v="0"/><x v="1"/><n v="5"/></r>'.repeat(5_000);
    const index = sheetIndexTestRecorder();
    const store = new WorkbookDocumentStore(
      open(buildPivotWorkbook({ cache: { recordsXml: many } }))
    );
    const opened = store.package;
    index.reset();
    pivotTablePreview(opened, { opened });
    // Control: the first preview builds the indexes of both sheets cold, the 12 cells of Data and
    // the 21 stored cells of Report, so the counter counts a cold build.
    expect([index.builds, index.cells, work.snapshot().coldIndexCells]).toEqual([2, 33, 33]);
    index.reset();
    store.transact([num('Data', 'E9', 1)]);
    // The commit derives the index of the new Data revision (13 cells) from its row delta and the
    // index of the opened revision (`adoptRowDelta`): no full build.
    expect([index.builds, index.cells]).toEqual([0, 0]);
    work.reset();
    const next = pivotTablePreview(store.package, { opened });
    expect(next.tables.map((t) => t.state)).toEqual(['unverified', 'unverified']);
    // The report sheet and every pivot part keep their objects, so only the changed source
    // sheet is compared, once for the shared cache: the 12 stored cells of the source range in
    // the new revision, and the same 12 in the old one to find a removed cell. A worksheet
    // changed, so the 12 cells are also checked for a formula whose result can have changed.
    // Every index that the preview reads exists already, so it builds none cold.
    expect(work.snapshot()).toMatchObject({
      previews: 1,
      tablePartsRead: 0,
      cachePartsRead: 0,
      outputCellsRead: 0,
      comparedCells: 36,
      coldIndexCells: 0,
      recordsPartsRead: 0,
    });
    expect([index.builds, index.cells]).toEqual([0, 0]);
    // A second read is the kept result: no second preview and no second build.
    work.reset();
    expect(pivotTablePreview(store.package, { opened })).toBe(next);
    expect(Object.values(work.snapshot()).every((n) => n === 0)).toBe(true);
    expect([index.builds, index.cells]).toEqual([0, 0]);
    // Control: a reparsed copy of the same content has no row delta, so its 13 Data cells and 21
    // Report cells are a cold build, and its parts are read again.
    const reparsed = open(saveXlsx(store.package));
    work.reset();
    pivotTablePreview(reparsed, { opened });
    expect(work.snapshot()).toMatchObject({ coldIndexCells: 34, tablePartsRead: 2 });
    expect(work.snapshot().recordsPartsRead).toBe(0);
  });
});

describe('cache owners', () => {
  test('a records read is not kept, so its tree goes with the call', () => {
    const pkg = open(buildPivotWorkbook());
    const cache = pivotTablePreview(pkg).caches[0]!.definition!;
    expect(readPivotCacheRecords(pkg, cache.partName).ok).toBe(true);
    expect(readPivotCacheRecords(pkg, cache.partName).ok).toBe(true);
    expect(work.snapshot().recordsPartsRead).toBe(2);
  });

  test('the preview caches keep no package alive', async () => {
    const refs: WeakRef<object>[] = [];
    (() => {
      const store = new WorkbookDocumentStore(open(buildPivotWorkbook()));
      const opened = store.package;
      store.transact([num('Data', 'C2', 25)]);
      pivotTablePreview(store.package, { opened });
      pivotTablePreview(opened);
      refs.push(new WeakRef(opened), new WeakRef(store.package));
      for (const part of store.package.parts.values()) refs.push(new WeakRef(part));
    })();
    for (let i = 0; i < 10 && refs.some((r) => r.deref() !== undefined); i += 1) {
      await Bun.sleep(0);
      Bun.gc(true);
    }
    expect(refs.filter((r) => r.deref() !== undefined)).toHaveLength(0);
  });

  test('control: a package that something still holds stays alive, so the check can fail', async () => {
    const held: XlsxPackage[] = [];
    let ref: WeakRef<object> | undefined;
    (() => {
      const pkg = open(buildPivotWorkbook());
      pivotTablePreview(pkg);
      held.push(pkg);
      ref = new WeakRef(pkg);
    })();
    for (let i = 0; i < 3; i += 1) {
      await Bun.sleep(0);
      Bun.gc(true);
    }
    expect(ref!.deref()).toBe(held[0]);
  });
});
