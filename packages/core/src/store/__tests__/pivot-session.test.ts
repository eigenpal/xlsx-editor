// The stale state of a report after an edit of the session (change `workbook-pivot-tables`,
// task 1.4; design, "Report lifecycle", step 4: a source edit is an invalidation for every
// report that shares the cache). The preview compares the opened package with the current one.
// It never refreshes: the stored cells stay as they are, marked stale.

import { beforeEach, describe, expect, test } from 'bun:test';
import {
  buildPivotWorkbook,
  PIVOT_REPORT_CASES,
  type PivotReportCase,
} from '../../../../../scripts/fixtures/pivot-report-cases.ts';
import { readXlsx, WorkbookDocumentStore, type WorkbookOp } from '../index.ts';
import { pivotTablePreview } from '../pivot/pivot-preview.ts';
import { pivotWorkTestRecorder } from '../pivot/pivot-work.ts';

const work = pivotWorkTestRecorder();
beforeEach(() => work.reset());

function storeOf(bytes: Uint8Array): WorkbookDocumentStore {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error(read.error.reason);
  return new WorkbookDocumentStore(read.pkg);
}

const num = (sheet: string, ref: string, value: number): WorkbookOp => ({
  op: 'setCellValue',
  sheet,
  ref,
  value: { type: 'number', value },
});

/** The stale reasons of each report after `ops`, compared with the opened package. */
function staleAfter(bytes: Uint8Array, ops: readonly WorkbookOp[]) {
  const store = storeOf(bytes);
  const opened = store.package;
  const result = store.transact(ops);
  if (!result.ok) throw new Error(result.rejection.code);
  return pivotTablePreview(store.package, { opened }).tables.map((t) => [t.name, t.state, t.stale]);
}

describe('stale feedback after an edit of the session', () => {
  test('a source edit (East/A 10 to 25) marks both reports that share the cache stale', () => {
    expect(staleAfter(buildPivotWorkbook(), [num('Data', 'C2', 25)])).toEqual([
      ['Sales', 'stale', ['source-edited']],
      ['Filtered', 'stale', ['source-edited']],
    ]);
  });

  test('the stored output is not recalculated: the cells keep the stored values', () => {
    const store = storeOf(buildPivotWorkbook());
    const opened = store.package;
    store.transact([num('Data', 'C2', 25)]);
    const preview = pivotTablePreview(store.package, { opened });
    expect(preview.tables[0]!.storedCells).toBe(17);
    // The report sheet part is the same object: the preview wrote nothing.
    const report = '/xl/worksheets/sheet2.xml';
    expect(store.package.parts.get(report)).toBe(opened.parts.get(report));
    expect(work.snapshot().recordsPartsRead).toBe(0);
  });

  test('an edit outside the source range, and a format change in it, change nothing', () => {
    expect(staleAfter(buildPivotWorkbook(), [num('Data', 'E9', 1)])).toEqual([
      ['Sales', 'unverified', []],
      ['Filtered', 'unverified', []],
    ]);
    expect(
      staleAfter(buildPivotWorkbook(), [
        { op: 'applyFormat', sheet: 'Data', ref: 'C2', patch: { bold: true } },
      ])
    ).toEqual([
      ['Sales', 'unverified', []],
      ['Filtered', 'unverified', []],
    ]);
  });

  test('an edit and its undo leave the report as it was', () => {
    const store = storeOf(buildPivotWorkbook());
    const opened = store.package;
    store.transact([num('Data', 'C2', 25)]);
    expect(pivotTablePreview(store.package, { opened }).tables[0]!.stale).toEqual([
      'source-edited',
    ]);
    expect(store.undo().ok).toBe(true);
    expect(pivotTablePreview(store.package, { opened }).tables[0]!.stale).toEqual([]);
    expect(store.redo().ok).toBe(true);
    expect(pivotTablePreview(store.package, { opened }).tables[0]!.stale).toEqual([
      'source-edited',
    ]);
  });

  test('a cleared source cell is a source edit', () => {
    expect(
      staleAfter(buildPivotWorkbook(), [{ op: 'clearValues', sheet: 'Data', ref: 'C3' }])
    ).toEqual([
      ['Sales', 'stale', ['source-edited']],
      ['Filtered', 'stale', ['source-edited']],
    ]);
  });

  test('an edit of a stored output cell marks only its report', () => {
    expect(staleAfter(buildPivotWorkbook(), [num('Report', 'D7', 99)])).toEqual([
      ['Sales', 'stale', ['output-edited']],
      ['Filtered', 'unverified', []],
    ]);
  });

  test('an unresolved source counts every worksheet edit, an external source none', () => {
    const named = (name: PivotReportCase) => PIVOT_REPORT_CASES[name]();
    expect(staleAfter(named('named-source'), [num('Data', 'E9', 1)])[0]![2]).toEqual([
      'source-edited',
    ]);
    expect(staleAfter(named('external'), [num('Data', 'C2', 25)])[0]![2]).toEqual([]);
    // A missing cache has no known source either.
    expect(staleAfter(named('missing-cache'), [num('Data', 'E9', 1)])[0]![2]).toEqual([
      'source-edited',
    ]);
  });

  test('the comparison visits only the stored cells of the compared ranges', () => {
    const store = storeOf(buildPivotWorkbook());
    const opened = store.package;
    pivotTablePreview(opened);
    store.transact([num('Data', 'C2', 25)]);
    work.reset();
    pivotTablePreview(store.package, { opened });
    // The source range A1:C4 holds 12 stored cells, compared once for the cache that both
    // reports share. After a change, the old revision is not walked. The output ranges are the same part
    // objects, so they cost nothing. The pivot parts are the same objects, so none is read.
    const counts = work.snapshot();
    expect(counts.comparedCells).toBe(12);
    expect(counts.comparedCells).toBeGreaterThan(0);
    expect(counts.cachePartsRead).toBe(0);
    expect(counts.tablePartsRead).toBe(0);
  });
});
