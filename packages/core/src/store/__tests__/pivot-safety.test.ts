// Hostile and damaged pivot parts, and the refresh control of the report preview (change
// `workbook-pivot-tables`, tasks 1.3 and 1.4; AGENTS.md, "Security"). Work check
// `report.preview`: count the stored output reads, and require zero refreshes and zero source
// requests during a preview. Its fault is a preview that starts a refresh from a stored refresh
// preference: the check below rejects it for that reason.

import { afterEach, beforeEach, describe, expect, test } from 'bun:test';
import {
  buildPivotWorkbook,
  PIVOT_REPORT_CASES,
  SALES,
} from '../../../../../scripts/fixtures/pivot-report-cases.ts';
import { readXlsx, WorkbookDocumentStore, type XlsxPackage } from '../index.ts';
import {
  pivotTablePreview,
  previewWithBudget,
  type PivotTablePreview,
} from '../pivot/pivot-preview.ts';
import { readPivotCacheRecords } from '../pivot/pivot-records.ts';
import { readPivotPart } from '../pivot/pivot-parts.ts';
import { parseXmlPart } from '../package/tree.ts';
import { pivotWorkTestRecorder, type PivotWorkCounter } from '../pivot/pivot-work.ts';

const work = pivotWorkTestRecorder();
beforeEach(() => work.reset());

function open(bytes: Uint8Array): XlsxPackage {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error(read.error.reason);
  return read.pkg;
}

// ---------------------------------------------------------------- the network guard

const realFetch = globalThis.fetch;
let requests = 0;
beforeEach(() => {
  requests = 0;
  globalThis.fetch = (() => {
    requests += 1;
    return Promise.reject(new Error('no network in the report preview'));
  }) as unknown as typeof fetch;
});
afterEach(() => {
  globalThis.fetch = realFetch;
});

// ---------------------------------------------------------------- the work check

interface PreviewWork {
  readonly counts: Readonly<Record<PivotWorkCounter, number>>;
  /** What the check refuses: each reason that a preview did more than read stored content. */
  readonly violations: readonly string[];
}

/**
 * Run `preview` on `pkg` and check it as `report.preview` requires: it reads stored output,
 * reads no records (a refresh regroups from them), changes no part (a refresh writes output),
 * and sends no request (a source read). Call it on a package that no preview read before: a
 * warm preview reads no output, because the output walk is cached for each part.
 */
function checkPreview(
  pkg: XlsxPackage,
  preview: (pkg: XlsxPackage) => { readonly pkg: XlsxPackage; readonly preview: PivotTablePreview }
): PreviewWork {
  work.reset();
  const parts = new Map(pkg.parts);
  const before = requests;
  const run = preview(pkg);
  const counts = work.snapshot();
  const violations: string[] = [];
  if (counts.recordsPartsRead > 0) violations.push('read cache records');
  if (run.pkg !== pkg || [...run.pkg.parts].some(([k, v]) => parts.get(k) !== v))
    violations.push('changed the package');
  if (requests > before) violations.push('sent a request');
  if (counts.outputCellsRead === 0 && run.preview.tables.some((t) => t.storedCells > 0))
    violations.push('reported output without reading it');
  return { counts, violations };
}

const corePreview = (pkg: XlsxPackage) => ({ pkg, preview: pivotTablePreview(pkg) });

describe('report.preview: zero refreshes and zero source requests', () => {
  for (const name of ['refresh-on-open', 'external', 'shared', 'missing-records'] as const)
    test(`${name}: the preview reads stored output only`, () => {
      const pkg = open(PIVOT_REPORT_CASES[name]());
      const run = checkPreview(pkg, corePreview);
      expect(run.violations).toEqual([]);
      expect(run.counts.outputCellsRead).toBe(27);
      expect(run.counts.recordsPartsRead).toBe(0);
      expect(requests).toBe(0);
    });

  test('fault: a preview that honors refreshOnLoad by regrouping the records is rejected', () => {
    const pkg = open(PIVOT_REPORT_CASES['refresh-on-open']());
    const refreshing = (p: XlsxPackage) => {
      const preview = pivotTablePreview(p);
      for (const cache of preview.caches)
        if (cache.definition?.refreshOnLoad) readPivotCacheRecords(p, cache.partName);
      return { pkg: p, preview };
    };
    expect(checkPreview(pkg, refreshing).violations).toEqual(['read cache records']);
  });

  test('fault: a preview that writes refreshed output is rejected', () => {
    const pkg = open(PIVOT_REPORT_CASES['refresh-on-open']());
    const writing = (p: XlsxPackage) => {
      const store = new WorkbookDocumentStore(p);
      store.transact([
        { op: 'setCellValue', sheet: 'Report', ref: 'D7', value: { type: 'number', value: 75 } },
      ]);
      return { pkg: store.package, preview: pivotTablePreview(store.package) };
    };
    expect(checkPreview(pkg, writing).violations).toEqual(['changed the package']);
  });

  test('fault: a preview that fetches an external source is rejected', () => {
    const pkg = open(PIVOT_REPORT_CASES.external());
    const fetching = (p: XlsxPackage) => {
      void globalThis.fetch('https://example.invalid/').catch(() => undefined);
      return corePreview(p);
    };
    expect(checkPreview(pkg, fetching).violations).toEqual(['sent a request']);
  });
});

describe('hostile and damaged parts', () => {
  test('file names are values: __proto__ report and field names', () => {
    const fields =
      '<cacheField name="__proto__"><sharedItems><s v="constructor"/></sharedItems></cacheField>' +
      '<cacheField name="constructor"><sharedItems/></cacheField><cacheField name="prototype"><sharedItems/></cacheField>';
    const pkg = open(
      buildPivotWorkbook({
        cache: { fieldsXml: fields },
        reports: [{ ...SALES, name: '__proto__' }],
      })
    );
    const preview = pivotTablePreview(pkg);
    expect(preview.tables[0]!.name).toBe('__proto__');
    expect(preview.caches[0]!.definition!.fields.map((f) => f.name)).toEqual([
      '__proto__',
      'constructor',
      'prototype',
    ]);
    expect(({} as Record<string, unknown>).constructor).toBe(Object);
  });

  test('a location that names the whole grid costs the cells that exist', () => {
    const pkg = open(buildPivotWorkbook({ reports: [{ ...SALES, ref: 'A1:XFD1048576' }] }));
    const report = pivotTablePreview(pkg).tables[0]!;
    expect(report.storedCells).toBe(17);
    expect(work.snapshot().outputCellsRead).toBe(17);
  });

  test('many locations over the whole grid stop at the cell budget of the preview', () => {
    // Distinct boxes, so the cache of complete walks does not answer for them.
    const reports = [
      SALES,
      ...Array.from({ length: 20 }, (_, i) => ({
        ...SALES,
        name: `W${i}`,
        ref: `A1:XFD${1048576 - i}`,
        output: undefined,
      })),
    ];
    const pkg = open(buildPivotWorkbook({ reports }));
    const preview = previewWithBudget(pkg, undefined, 100);
    expect(work.snapshot().outputCellsRead).toBe(100);
    const limited = preview.tables.filter((t) => t.problems.some((p) => p.code === 'work-limit'));
    expect(limited.length).toBeGreaterThan(0);
    // A report that the budget did not finish keeps the cells that it counted: never more.
    for (const t of limited) expect(t.storedCells).toBeLessThanOrEqual(17);
    // A comparison that the budget stops marks its reports stale: it never claims no change.
    const store = new WorkbookDocumentStore(open(buildPivotWorkbook()));
    const opened = store.package;
    store.transact([
      { op: 'setCellValue', sheet: 'Data', ref: 'E9', value: { type: 'number', value: 1 } },
    ]);
    expect(previewWithBudget(store.package, opened, 30).tables[0]!.stale).toEqual([
      'source-edited',
    ]);
    // The stopped walk is not kept: a preview with the full budget finds no source change.
    expect(pivotTablePreview(store.package, { opened }).tables[0]!.stale).toEqual([]);
  });

  test('stated counts and ids at their type maximum allocate nothing', () => {
    const fields =
      '<cacheField name="R"><sharedItems count="4294967295"><s v="x"/></sharedItems></cacheField>' +
      '<cacheField name="P"><sharedItems count="4294967295"/></cacheField><cacheField name="A"><sharedItems/></cacheField>';
    const pkg = open(
      buildPivotWorkbook({
        cache: {
          fieldsXml: fields,
          attrs: 'recordCount="4294967295" missingItemsLimit="4294967295"',
        },
        reports: [{ ...SALES, cacheId: 4294967295 }],
      })
    );
    const preview = pivotTablePreview(pkg);
    expect(preview.caches[0]!.definition!.statedRecordCount).toBe(4294967295);
    expect(preview.caches[0]!.definition!.fields[0]!.items).toHaveLength(1);
    expect(preview.tables[0]!.problems.map((p) => p.code)).toEqual(['unlisted-cache']);
  });

  test('bad locations and field indexes are named, never trusted', () => {
    const bad = (ref: string, extra = {}) =>
      pivotTablePreview(open(buildPivotWorkbook({ reports: [{ ...SALES, ref, ...extra }] })))
        .tables[0]!;
    expect(bad('A0:B2')).toMatchObject({ state: 'unavailable', storedCells: 0 });
    expect(bad('A1:B2:C3').problems.map((p) => p.code)).toEqual(['bad-location']);
    expect(bad('A3:D7', { firstDataRow: 9 }).problems.map((p) => p.code)).toEqual([
      'location-offset',
    ]);
    expect(bad('A3:D7', { rows: [2147483647] }).problems.map((p) => p.code)).toEqual([
      'bad-field-index',
    ]);
    // A negative row index names no field; it is kept and not resolved.
    expect(bad('A3:D7', { rows: [-2, 0] })).toMatchObject({
      problems: [],
      fields: { rows: [-2, 0] },
    });
    expect(
      bad('A3:D7', { pivotFields: 2, cols: [], data: [1] }).problems.map((p) => p.code)
    ).toEqual(['field-count']);
  });

  test('a malformed, entity-bearing, or Strict report part is refused without reading it in part', () => {
    const cases: [string, string][] = [
      ['<pivotTableDefinition', 'malformed'],
      [
        '<?xml version="1.0"?><!DOCTYPE x [<!ENTITY a "aaaa">]><pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="&a;"/>',
        'malformed',
      ],
      [
        '<pivotTableDefinition xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main" name="S" cacheId="5"/>',
        'wrong-root',
      ],
    ];
    for (const [rawXml, detail] of cases) {
      const report = pivotTablePreview(
        open(buildPivotWorkbook({ reports: [{ ...SALES, rawXml }] }))
      ).tables[0]!;
      expect(report).toMatchObject({
        state: 'unavailable',
        name: '',
        problems: [{ code: 'unreadable-part', detail }],
      });
    }
  });

  test('an unreadable cache keeps the stored output and names the cache', () => {
    const pkg = open(buildPivotWorkbook({ cache: { rawXml: '<pivotCacheDefinition' } }));
    const preview = pivotTablePreview(pkg);
    expect(preview.caches[0]).toMatchObject({ failure: 'malformed', reports: 2 });
    expect(preview.tables[0]).toMatchObject({
      state: 'unverified',
      problems: [{ code: 'unreadable-cache', detail: 'malformed' }],
    });
  });

  test('a part past the read caps is refused with past-limit', () => {
    const pkg = open(buildPivotWorkbook());
    expect(
      readPivotPart(pkg, '/xl/pivotTables/pivotTable1.xml', 'pivotTableDefinition', {
        maxBytes: 64,
      })
    ).toEqual({
      ok: false,
      reason: 'past-limit',
    });
    expect(
      readPivotPart(pkg, '/xl/pivotTables/pivotTable1.xml', 'pivotTableDefinition', {
        maxBytes: 1 << 20,
        maxElements: 3,
      })
    ).toEqual({ ok: false, reason: 'past-limit' });
    expect(readPivotPart(pkg, '/xl/none.xml', 'pivotTableDefinition')).toEqual({
      ok: false,
      reason: 'missing',
    });
  });

  test('an external records relationship is never resolved', () => {
    // The cache names `rId1`, and its relationship part makes `rId1` an external target.
    const pkg = open(buildPivotWorkbook({ cache: { records: 'absent', attrs: 'r:id="rId1"' } }));
    const rels = '/xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels';
    const tree = parseXmlPart(
      rels,
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target="https://example.invalid/records.xml" TargetMode="External"/></Relationships>'
    );
    if (!tree.ok) throw new Error(tree.reason);
    const parts = new Map(pkg.parts);
    parts.set(rels, { kind: 'xml', partName: rels, xml: tree.part });
    const preview = pivotTablePreview({ parts });
    expect(preview.caches[0]!.definition!.records).toBe('unavailable');
    expect(readPivotCacheRecords({ parts }, preview.caches[0]!.partName)).toEqual({
      ok: false,
      reason: 'not-stored',
    });
    expect(requests).toBe(0);
  });
});
