// Pivot table parts through open, edit, save, and reopen (change `workbook-pivot-tables`, task
// 1.3): each report, cache, and records part is written byte for byte, with its relationships
// and content type, and the existing structural refusals stay. The package keeps these parts
// as bytes (`package.ts`), so the preview cannot change them.

import { describe, expect, test } from 'bun:test';
import { readZip } from '@eigenpal/ooxml-core';
import {
  PIVOT_CONTENT_TYPE,
  PIVOT_REPORT_CASES,
  UNKNOWN_EXTENSION_MARK,
  type PivotReportCase,
} from '../../../../../scripts/fixtures/pivot-report-cases.ts';
import { contentTypeOf, readXlsx, saveXlsx, WorkbookDocumentStore } from '../index.ts';
import { pivotTablePreview, type PivotTablePreview } from '../pivot/pivot-preview.ts';

const CASES: readonly PivotReportCase[] = [
  'shared',
  'missing-records',
  'dangling-records',
  'external',
  'unknown-extensions',
  'invalid-cache',
  'refresh-on-open',
  'missing-cache',
  'bad-records',
  'overlapping',
];

const PIVOT_PART = /^\/xl\/(pivotTables|pivotCache)\/|^\/xl\/connections\.xml$/;

function entries(bytes: Uint8Array): Map<string, Uint8Array> {
  const zip = readZip(bytes);
  if (!zip.ok) throw new Error(zip.reason);
  return new Map([...zip.entries].map(([k, v]) => [k.startsWith('/') ? k : `/${k}`, v]));
}

/** What a reopen must keep of a preview: every field but the part objects. */
const summary = (p: PivotTablePreview) => JSON.stringify(p);

describe('pivot parts through save and reopen', () => {
  for (const name of CASES)
    test(`${name}: an unrelated edit keeps every pivot part byte for byte`, () => {
      const original = PIVOT_REPORT_CASES[name]();
      const read = readXlsx(original);
      if (!read.ok) throw new Error(read.error.reason);
      const before = summary(pivotTablePreview(read.pkg));
      const store = new WorkbookDocumentStore(read.pkg);
      expect(
        store.transact([
          { op: 'setCellValue', sheet: 'Data', ref: 'E9', value: { type: 'number', value: 1 } },
        ]).ok
      ).toBe(true);
      const saved = saveXlsx(store.package);
      const was = entries(original);
      const now = entries(saved);
      const pivotParts = [...was.keys()].filter((k) => PIVOT_PART.test(k));
      expect(pivotParts.length).toBeGreaterThan(0);
      for (const part of pivotParts) expect(now.get(part)).toEqual(was.get(part)!);
      const reopened = readXlsx(saved);
      if (!reopened.ok) throw new Error(reopened.error.reason);
      for (const part of pivotParts.filter((p) => !p.includes('/_rels/')))
        expect(contentTypeOf(reopened.pkg, part)).toBe(contentTypeOf(read.pkg, part));
      expect(summary(pivotTablePreview(reopened.pkg))).toBe(before);
    });

  test('unknown extension content is in the saved bytes', () => {
    const read = readXlsx(PIVOT_REPORT_CASES['unknown-extensions']());
    if (!read.ok) throw new Error(read.error.reason);
    const text = new TextDecoder().decode(
      entries(saveXlsx(read.pkg)).get('/xl/pivotTables/pivotTable1.xml')
    );
    expect(text).toContain(UNKNOWN_EXTENSION_MARK);
    expect(contentTypeOf(read.pkg, '/xl/pivotTables/pivotTable1.xml')).toBe(
      PIVOT_CONTENT_TYPE.table
    );
  });

  test('the workbook keeps its cache list after a save', () => {
    const read = readXlsx(PIVOT_REPORT_CASES.shared());
    if (!read.ok) throw new Error(read.error.reason);
    const text = new TextDecoder().decode(entries(saveXlsx(read.pkg)).get('/xl/workbook.xml'));
    expect(text).toContain('<pivotCache cacheId="5" r:id="rIdX1"/>');
  });
});

describe('structural refusals stay', () => {
  for (const sheet of ['Report', 'Data'])
    test(`inserting rows on ${sheet} is refused and names the pivot table`, () => {
      const read = readXlsx(PIVOT_REPORT_CASES.shared());
      if (!read.ok) throw new Error(read.error.reason);
      const store = new WorkbookDocumentStore(read.pkg);
      const result = store.transact([{ op: 'insertRows', sheet, start: 1, count: 1 }]);
      expect(result.ok).toBe(false);
      if (result.ok) return;
      expect(result.rejection.code).toBe('structure-blocked');
      expect(result.rejection.about?.kind).toBe('pivot-table');
      expect(store.package).toBe(read.pkg);
    });
});
