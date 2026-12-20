// The report preview of core (change `workbook-pivot-tables`, tasks 1.2 to 1.4) over each
// synthetic case of `scripts/fixtures/pivot-report-cases.ts`: report ownership, the shared
// cache, typed items, the records state, the output state, unread content, and the problems.
// The work check is `report.preview` (`openspec/changes/workbook-pro-modules/work-checks.md`).

import { beforeEach, describe, expect, test } from 'bun:test';
import {
  PIVOT_REPORT_CASES,
  type PivotReportCase,
} from '../../../../../scripts/fixtures/pivot-report-cases.ts';
import { readXlsx, type XlsxPackage } from '../index.ts';
import {
  pivotOutputOwner,
  pivotTablePreview,
  type PivotReportProblemCode,
} from '../pivot/pivot-preview.ts';
import { pivotWorkTestRecorder } from '../pivot/pivot-work.ts';

const work = pivotWorkTestRecorder();
beforeEach(() => work.reset());

function open(name: PivotReportCase): XlsxPackage {
  const read = readXlsx(PIVOT_REPORT_CASES[name]());
  if (!read.ok) throw new Error(`${name}: ${read.error.reason}`);
  return read.pkg;
}

const CACHE = '/xl/pivotCache/pivotCacheDefinition1.xml';

/** The state and problems of each report, by name. */
function states(pkg: XlsxPackage) {
  return Object.fromEntries(
    pivotTablePreview(pkg).tables.map((t) => [
      t.name,
      { state: t.state, stale: t.stale, problems: t.problems.map((p) => p.code).sort() },
    ])
  );
}

describe('the worked case: two reports that share one cache', () => {
  test('each report has its sheet, cache, location, and fields', () => {
    const preview = pivotTablePreview(open('shared'));
    expect(preview.problems).toEqual([]);
    const [sales, filtered] = preview.tables;
    expect(sales).toMatchObject({
      partName: '/xl/pivotTables/pivotTable1.xml',
      name: 'Sales',
      sheet: 'Report',
      cacheId: 5,
      cachePart: CACHE,
      state: 'unverified',
      stale: [],
      storedCells: 17,
      style: 'PivotStyleLight16',
      unread: [],
      problems: [],
      location: {
        ref: 'A3:D7',
        box: [2, 0, 6, 3],
        firstHeaderRow: 1,
        firstDataRow: 2,
        firstDataCol: 1,
        rowPageCount: 0,
        colPageCount: 0,
      },
      fields: {
        pivotFields: 3,
        rows: [0],
        cols: [1],
        pages: [],
        values: [{ field: 2, name: 'Sum of Amount' }],
      },
    });
    // The page field of `Filtered` is at F1:G1, above its location: not part of its output.
    expect(filtered).toMatchObject({
      name: 'Filtered',
      cachePart: CACHE,
      storedCells: 2,
      location: { ref: 'F3:F4', rowPageCount: 1, colPageCount: 1 },
      fields: { rows: [], cols: [], pages: [1] },
    });
  });

  test('the shared cache is read once, with typed items and its source', () => {
    const preview = pivotTablePreview(open('shared'));
    expect(work.snapshot()).toMatchObject({
      previews: 1,
      tablePartsRead: 2,
      cachePartsRead: 1,
      // The indexed cells of the rows of each location: 19 in rows 3 to 7 for `Sales`, and 8 in
      // rows 3 and 4 for `Filtered`.
      outputCellsRead: 27,
      comparedCells: 0,
      recordsPartsRead: 0,
      recordsRead: 0,
    });
    expect(preview.caches).toHaveLength(1);
    const [cache] = preview.caches;
    expect(cache).toMatchObject({ partName: CACHE, cacheIds: [5], reports: 2 });
    expect(cache!.definition).toMatchObject({
      source: {
        type: 'worksheet',
        availability: 'workbook',
        sheet: 'Data',
        ref: 'A1:C4',
        box: [0, 0, 3, 2],
      },
      records: 'stored',
      recordsPart: '/xl/pivotCache/pivotCacheRecords1.xml',
      statedRecordCount: 3,
      invalid: false,
      saveData: true,
      refreshOnLoad: false,
      enableRefresh: true,
      unread: [],
    });
    expect(cache!.definition!.fields).toEqual([
      {
        name: 'Region',
        items: [
          { kind: 'string', value: 'East' },
          { kind: 'string', value: 'West' },
        ],
      },
      {
        name: 'Product',
        items: [
          { kind: 'string', value: 'A' },
          { kind: 'string', value: 'B' },
        ],
      },
      { name: 'Amount', items: [] },
    ]);
  });

  test('a warm read costs nothing, and a new revision reads only what changed', () => {
    const pkg = open('shared');
    const first = pivotTablePreview(pkg);
    work.reset();
    expect(pivotTablePreview(pkg)).toBe(first);
    expect(Object.values(work.snapshot()).every((n) => n === 0)).toBe(true);
    // A revision that keeps every pivot part object reads no part again.
    const next: XlsxPackage = { parts: new Map(pkg.parts) };
    pivotTablePreview(next);
    expect(work.snapshot()).toMatchObject({ previews: 1, tablePartsRead: 0, cachePartsRead: 0 });
  });

  test('output ownership is certain only inside one location', () => {
    const preview = pivotTablePreview(open('shared'));
    expect(pivotOutputOwner(preview, 'Report', 4, 1)).toMatchObject({ name: 'Sales' });
    expect(pivotOutputOwner(preview, 'Report', 3, 5)).toMatchObject({ name: 'Filtered' });
    // The page field area and the source sheet are not owned.
    expect(pivotOutputOwner(preview, 'Report', 0, 5)).toBeUndefined();
    expect(pivotOutputOwner(preview, 'Data', 4, 1)).toBeUndefined();
    const overlapping = pivotTablePreview(open('overlapping'));
    expect(pivotOutputOwner(overlapping, 'Report', 3, 3)).toBe('ambiguous');
    expect(pivotOutputOwner(overlapping, 'Report', 3, 0)).toMatchObject({ name: 'Sales' });
  });
});

describe('cache variants', () => {
  test('missing records: the stored cells are the output, and nothing claims a current result', () => {
    const pkg = open('missing-records');
    const preview = pivotTablePreview(pkg);
    expect(preview.caches[0]!.definition).toMatchObject({ records: 'not-saved', saveData: false });
    expect(preview.caches[0]!.definition!.recordsPart).toBeUndefined();
    expect(states(pkg)).toEqual({
      Sales: { state: 'unverified', stale: [], problems: [] },
      Filtered: { state: 'unverified', stale: [], problems: [] },
    });
    expect(work.snapshot().recordsPartsRead).toBe(0);
  });

  test('a records relationship that names no part is unavailable', () => {
    expect(pivotTablePreview(open('dangling-records')).caches[0]!.definition!.records).toBe(
      'unavailable'
    );
  });

  test('an external source keeps its connection and its refresh preference, inert', () => {
    const preview = pivotTablePreview(open('external'));
    expect(preview.caches[0]!.definition).toMatchObject({
      source: { type: 'external', availability: 'external', connectionId: 1 },
      records: 'not-saved',
      refreshOnLoad: true,
    });
    expect(preview.tables.map((t) => t.state)).toEqual(['unverified', 'unverified']);
  });

  test('a source that the workbook does not hold, a named source, and a consolidation', () => {
    const source = (name: PivotReportCase) =>
      pivotTablePreview(open(name)).caches[0]!.definition!.source;
    expect(source('missing-source')).toMatchObject({ availability: 'missing', sheet: 'Gone' });
    expect(source('named-source')).toMatchObject({
      availability: 'uncertain',
      name: 'SalesSource',
    });
    expect(source('consolidation')).toMatchObject({
      type: 'consolidation',
      availability: 'uncertain',
    });
  });

  test('unknown extensions are reported as unread content', () => {
    const preview = pivotTablePreview(open('unknown-extensions'));
    expect(preview.tables.map((t) => t.unread)).toEqual([['extension'], []]);
    expect(preview.caches[0]!.definition!.unread).toEqual(['extension']);
  });

  test('a stored invalid flag marks every report of the cache stale', () => {
    expect(states(open('invalid-cache'))).toEqual({
      Sales: { state: 'stale', stale: ['cache-invalid'], problems: [] },
      Filtered: { state: 'stale', stale: ['cache-invalid'], problems: [] },
    });
  });

  test('a location with no stored cell is missing output', () => {
    expect(states(open('missing-output'))).toEqual({
      Sales: { state: 'missing', stale: [], problems: [] },
    });
  });
});

describe('problems that the preview names and does not resolve', () => {
  const cases: readonly [PivotReportCase, readonly PivotReportProblemCode[]][] = [
    ['unlisted-cache', ['unlisted-cache']],
    ['missing-cache', ['missing-cache', 'unlisted-cache']],
    ['duplicate-field', ['duplicate-field']],
    ['bad-field-index', ['bad-field-index']],
    ['overlapping', ['overlapping-output']],
  ];
  for (const [name, codes] of cases)
    test(name, () => {
      const preview = pivotTablePreview(open(name));
      for (const t of preview.tables) {
        expect(t.problems.map((p) => p.code).sort()).toEqual([...codes]);
        // The stored output stays the output: a problem never hides or clears it.
        expect(t.state).toBe('unverified');
      }
    });

  test('a missing cache part has no cache entry', () => {
    expect(pivotTablePreview(open('missing-cache')).caches).toEqual([]);
  });

  test('a report whose cache is listed under another id', () => {
    const preview = pivotTablePreview(open('unlisted-cache'));
    expect(preview.caches[0]!.cacheIds).toEqual([9]);
  });
});
