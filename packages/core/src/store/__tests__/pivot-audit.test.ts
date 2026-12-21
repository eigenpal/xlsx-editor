// Regression controls for the report preview (change `workbook-pivot-tables`, tasks 1.3 and 1.4):
// frozen empty and unreadable results, repeated cache ids in either order, an `@invalid` flag on
// a refused cache, A1 spellings of `ST_Ref` (ECMA-376 Part 1, 18.18.62), source and owner sheets
// that a name does not identify, sheets whose index has problems, formula ranges that meet a
// source (`x:f/@ref`, 18.3.1.40), shared string cells compared by item (18.4.8), a records part
// with no records, and the weight that the preview cache charges.

import { describe, expect, test } from 'bun:test';
import { readZip, writeZip } from '@eigenpal/ooxml-core';
import {
  buildPivotWorkbook,
  PIVOT_CONTENT_TYPE,
  PIVOT_REL,
  SALES,
} from '../../../../../scripts/fixtures/pivot-report-cases.ts';
import {
  readXlsx,
  saveXlsx,
  WorkbookDocumentStore,
  type WorkbookOp,
  type XlsxPackage,
} from '../index.ts';
import { pivotOutputOwner, pivotTablePreview } from '../pivot/pivot-preview.ts';
import { readPivotCacheRecords } from '../pivot/pivot-records.ts';
import { pivotCacheInvalidations } from '../pivot/pivot-invalidation.ts';
import { storedBytes } from '../pivot/pivot-parts.ts';

const CACHE = '/xl/pivotCache/pivotCacheDefinition1.xml';
const CACHE2 = '/xl/pivotCache/pivotCacheDefinition2.xml';
const RECORDS = '/xl/pivotCache/pivotCacheRecords1.xml';
const REPORT = '/xl/pivotTables/pivotTable1.xml';
const WORKBOOK = '/xl/workbook.xml';
const WORKBOOK_RELS = '/xl/_rels/workbook.xml.rels';
const TYPES = '/[Content_Types].xml';
const DATA = '/xl/worksheets/sheet1.xml';
const REPORT_SHEET = '/xl/worksheets/sheet2.xml';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

type Zip = Map<string, Uint8Array>;
const text = (z: Zip, name: string) => new TextDecoder().decode(z.get(name)!);
const put = (z: Zip, name: string, value: string) => z.set(name, new TextEncoder().encode(value));
function replace(z: Zip, name: string, from: string, to: string) {
  const was = text(z, name);
  if (was.split(from).length !== 2) throw new Error(`${from} is not once in ${name}`);
  put(
    z,
    name,
    was.replace(from, () => to)
  );
}
const wrap = (inner: string) =>
  `<mc:AlternateContent xmlns:mc="${MC}"><mc:Fallback>${inner}</mc:Fallback></mc:AlternateContent>`;

function open(edit: (z: Zip) => void = () => undefined, base = buildPivotWorkbook()): XlsxPackage {
  const zip = readZip(base);
  if (!zip.ok) throw new Error(zip.reason);
  const z: Zip = new Map(zip.entries);
  edit(z);
  const read = readXlsx(writeZip(z));
  if (!read.ok) throw new Error(read.error.reason);
  return read.pkg;
}

const num = (sheet: string, ref: string, value: number): WorkbookOp => ({
  op: 'setCellValue',
  sheet,
  ref,
  value: { type: 'number', value },
});

function afterEdit(pkg: XlsxPackage, op: WorkbookOp): unknown[] {
  const store = new WorkbookDocumentStore(pkg);
  const result = store.transact([op]);
  if (!result.ok) throw new Error(result.rejection.code);
  return pivotTablePreview(store.package, { opened: pkg }).tables.map((t) => [t.name, t.stale]);
}

const codes = (pkg: XlsxPackage): unknown[] =>
  pivotTablePreview(pkg).tables.map((t) => t.problems.map((p) => p.code));

describe('frozen results with nothing to read', () => {
  test('the empty preview cannot be changed through one package and seen through another', () => {
    const empty = pivotTablePreview({ parts: new Map() } as unknown as XlsxPackage);
    const sales = pivotTablePreview(open()).tables[0]!;
    for (const list of [empty.tables, empty.caches, empty.problems])
      expect(() => (list as unknown[]).push(sales)).toThrow();
    const other = pivotTablePreview({ parts: new Map() } as unknown as XlsxPackage);
    expect(other.tables).toEqual([]);
    expect(pivotOutputOwner(other, 'Report', 2, 0)).toBeUndefined();
  });

  test('an unreadable report has frozen lists', () => {
    const bad = pivotTablePreview(
      open(undefined, buildPivotWorkbook({ reports: [{ ...SALES, rawXml: '<malformed' }] }))
    ).tables[0]!;
    expect(bad.problems.map((p) => p.code)).toContain('unreadable-part');
    expect(() => (bad.unread as string[]).push('olap')).toThrow();
    expect(Object.isFrozen(bad.fields.rows)).toBe(true);
  });
});

describe('a cache id that the workbook lists more than once', () => {
  /** A second cache over `Report`, listed with cache id 5 before or after the first. */
  const twice = (order: 'first' | 'last' | 'second-list', invalid: 'none' | 'first' | 'second') =>
    open((z) => {
      put(
        z,
        CACHE2,
        text(z, CACHE)
          .replace(' r:id="rId1"', invalid === 'second' ? ' invalid="1"' : '')
          .replace('sheet="Data"', 'sheet="Report"')
      );
      if (invalid === 'first') replace(z, CACHE, 'recordCount="3"', 'invalid="1" recordCount="3"');
      replace(
        z,
        WORKBOOK_RELS,
        '</Relationships>',
        `<Relationship Id="rIdX2" Type="${PIVOT_REL.cache}" Target="pivotCache/pivotCacheDefinition2.xml"/></Relationships>`
      );
      replace(
        z,
        TYPES,
        '</Types>',
        `<Override PartName="${CACHE2}" ContentType="${PIVOT_CONTENT_TYPE.cache}"/></Types>`
      );
      const a = '<pivotCache cacheId="5" r:id="rIdX1"/>';
      const b = '<pivotCache cacheId="5" r:id="rIdX2"/>';
      replace(
        z,
        WORKBOOK,
        a,
        order === 'first' ? a + b : order === 'last' ? b + a : `${a}</pivotCaches><pivotCaches>${b}`
      );
    });

  test('the answer is the same in every order: no cache is certain', () => {
    for (const order of ['first', 'last', 'second-list'] as const) {
      const pkg = twice(order, 'none');
      expect([order, pivotTablePreview(pkg).problems]).toEqual([
        order,
        [{ code: 'duplicate-cache-id', cacheId: 5 }],
      ]);
      expect([order, codes(pkg)]).toEqual([order, [['ambiguous-cache'], ['ambiguous-cache']]]);
      expect(pivotTablePreview(pkg).caches.map((c) => c.cacheIds)).toEqual([[5], [5]]);
      // An edit of either candidate source marks the reports.
      expect([order, afterEdit(pkg, num('Report', 'C2', 25))]).toEqual([
        order,
        [
          ['Sales', ['source-edited']],
          ['Filtered', ['source-edited']],
        ],
      ]);
    }
  });

  test('an invalid flag on either candidate marks the reports in every order', () => {
    for (const order of ['first', 'last'] as const)
      for (const invalid of ['first', 'second'] as const)
        expect([
          order,
          invalid,
          pivotTablePreview(twice(order, invalid)).tables.map((t) => t.stale),
        ]).toEqual([order, invalid, [['cache-invalid'], ['cache-invalid']]]);
  });

  test('an invalid flag on a cache that is refused for its lists still marks the reports', () => {
    const pkg = open((z) => {
      replace(z, CACHE, 'recordCount="3"', 'invalid="1" recordCount="3"');
      replace(z, CACHE, '<s v="East"/>', wrap('<s v="East"/>'));
    });
    const preview = pivotTablePreview(pkg);
    expect(preview.caches[0]).toMatchObject({ failure: 'ambiguous-order' });
    expect(preview.tables.map((t) => [t.state, t.stale])).toEqual([
      ['stale', ['cache-invalid']],
      ['stale', ['cache-invalid']],
    ]);
  });
});

describe('A1 spellings of a location and a source range', () => {
  const locate = (ref: string) =>
    pivotTablePreview(open((z) => replace(z, REPORT, 'ref="A3:D7"', `ref="${ref}"`))).tables[0]!;

  test('absolute, mixed, lower case, leading zero, and reversed spellings name one range', () => {
    for (const ref of ['$A$3:$D$7', 'A$3:D7', 'a3:d7', 'A03:D07', '$a$03:$D$0007', 'D7:A3']) {
      const sales = locate(ref);
      expect([ref, sales.location?.box, sales.state, sales.storedCells]).toEqual([
        ref,
        [2, 0, 6, 3],
        'unverified',
        17,
      ]);
    }
  });

  test('a cell outside the grid or more than one range is no location', () => {
    for (const ref of ['XFE1', 'A0', 'A1048577', 'A3:C3:D9', 'A3:', '$$A3', 'A3 D7'])
      expect([ref, locate(ref).problems.map((p) => p.code)]).toEqual([ref, ['bad-location']]);
  });

  test('an absolute source range resolves to the sheet', () => {
    const source = pivotTablePreview(
      open((z) => replace(z, CACHE, 'ref="A1:C4"', 'ref="$A$1:$C$4"'))
    ).caches[0]!.definition!.source;
    expect(source).toMatchObject({ availability: 'workbook', box: [0, 0, 3, 2] });
  });
});

describe('a source sheet that a name does not identify', () => {
  test('a sheet whose part is absent or not a worksheet is an uncertain source', () => {
    for (const edit of [
      (z: Zip) =>
        replace(
          z,
          WORKBOOK_RELS,
          'Target="worksheets/sheet1.xml"',
          'Target="worksheets/missing.xml"'
        ),
      (z: Zip) =>
        replace(
          z,
          DATA,
          'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"',
          'xmlns="urn:example"'
        ),
    ]) {
      const pkg = open(edit);
      expect(pivotTablePreview(pkg).caches[0]!.definition!.source.availability).toBe('uncertain');
      expect(afterEdit(pkg, num('Report', 'E9', 1))).toEqual([
        ['Sales', ['source-edited']],
        ['Filtered', ['source-edited']],
      ]);
    }
  });

  test('two sheets with the owner name leave the owner not certain', () => {
    const pkg = open((z) => replace(z, WORKBOOK, 'name="Data"', 'name="report"'));
    const preview = pivotTablePreview(pkg);
    expect(preview.tables.map((t) => [t.state, t.problems.map((p) => p.code)])).toEqual([
      ['unavailable', ['ambiguous-sheet']],
      ['unavailable', ['ambiguous-sheet']],
    ]);
    for (const sheet of ['Report', 'report'])
      expect(pivotOutputOwner(preview, sheet, 2, 0)).toBe('ambiguous');
  });
});

describe('a sheet whose index has problems', () => {
  const outOfOrder = (z: Zip, part: string) => replace(z, part, '<row r="3">', '<row r="4">');
  const wrapped = (z: Zip, part: string) =>
    put(
      z,
      part,
      text(z, part).replace(/<row r="3">.*?<\/row>/, (row) => wrap(row))
    );

  test('an owner sheet with a repeated or wrapped row is unavailable, and keeps its owner', () => {
    for (const edit of [outOfOrder, wrapped]) {
      const preview = pivotTablePreview(open((z) => edit(z, REPORT_SHEET)));
      expect(
        preview.tables.map((t) => [t.state, t.storedCells, t.problems.map((p) => p.code)])
      ).toEqual([
        ['unavailable', 0, ['unreadable-output']],
        ['unavailable', 0, ['unreadable-output']],
      ]);
      expect(pivotOutputOwner(preview, 'Report', 2, 0)).toMatchObject({ name: 'Sales' });
    }
  });

  test('a source sheet with a repeated or wrapped row is an uncertain source', () => {
    for (const edit of [outOfOrder, wrapped]) {
      const pkg = open((z) => edit(z, DATA));
      expect(afterEdit(pkg, num('Report', 'H20', 1))).toEqual([
        ['Sales', ['source-edited']],
        ['Filtered', ['source-edited']],
      ]);
    }
  });
});

describe('a formula range that meets the source', () => {
  /**
   * The source is `B1:C4`. Cell `A2` holds `master` with `@ref` `A2:B2`, so `B2` holds a result of
   * the formula of `A2` and holds no `x:f` itself.
   */
  const follower = (master: string, calc = '') =>
    open((z) => {
      replace(z, CACHE, 'ref="A1:C4"', 'ref="B1:C4"');
      put(
        z,
        DATA,
        text(z, DATA).replace(/<c r="A2" t="inlineStr">.*?<\/c>/, `<c r="A2">${master}<v>0</v></c>`)
      );
      if (calc) replace(z, WORKBOOK, 'calcId="191029"', `calcId="191029" ${calc}`);
    });
  const BOTH = [['source-formula'], ['source-formula']];

  test('an array, a data table, or a wrapped master outside the source marks the reports', () => {
    for (const master of [
      '<f t="array" ref="A2:B2">E2:F2</f>',
      '<f t="dataTable" ref="A2:B2" dt2D="0" dtr="0" r1="E1"/>',
      wrap('<f t="array" ref="A2:B2">E2:F2</f>'),
    ]) {
      const staleOn: unknown[] = pivotTablePreview(
        follower(master, 'fullCalcOnLoad="1"')
      ).tables.map((t) => t.stale);
      expect([master, staleOn]).toEqual([master, BOTH]);
      expect([
        master,
        afterEdit(follower(master), num('Report', 'H20', 1)).map((r) => (r as unknown[])[1]),
      ]).toEqual([master, BOTH]);
    }
  });

  test('the control: a master whose range does not meet the source marks nothing', () => {
    const pkg = follower('<f t="array" ref="A2:A3">E2:E3</f>', 'fullCalcOnLoad="1"');
    expect(pivotTablePreview(pkg).tables.map((t) => t.stale)).toEqual([[], []]);
  });
});

describe('shared string cells compared by item', () => {
  /** A saved copy whose `sheet!ref` holds `value` as a shared string. */
  function copyWith(sheet: string, ref: string, value: string): XlsxPackage {
    const store = new WorkbookDocumentStore(open());
    const op: WorkbookOp = { op: 'setCellValue', sheet, ref, value: { type: 'string', value } };
    expect(store.transact([op]).ok).toBe(true);
    const read = readXlsx(saveXlsx(store.package));
    if (!read.ok) throw new Error(read.error.reason);
    return read.pkg;
  }

  test('a recovered string change at the same index flags the save copy of the source', () => {
    const opened = copyWith('Data', 'A2', 'East');
    expect(pivotCacheInvalidations(copyWith('Data', 'A2', 'East'), opened)).toEqual([]);
    expect(pivotCacheInvalidations(copyWith('Data', 'A2', 'West'), opened)).toEqual([
      { op: 'invalidatePivotCache', part: CACHE },
    ]);
    const output = copyWith('Report', 'A5', 'East');
    expect(pivotCacheInvalidations(copyWith('Report', 'A5', 'West'), output)).toEqual([]);
  });

  test('an edit that keeps the shared string index is still seen in the source and the output', () => {
    for (const [sheet, ref, want] of [
      ['Data', 'A2', [['source-edited'], ['source-edited']]],
      ['Report', 'A5', [['output-edited'], []]],
    ] as const) {
      const opened = copyWith(sheet, ref, 'East');
      const same = copyWith(sheet, ref, 'East');
      const other = copyWith(sheet, ref, 'West');
      const stale = (pkg: XlsxPackage): unknown[] =>
        pivotTablePreview(pkg, { opened }).tables.map((t) => t.stale);
      expect([sheet, stale(same)]).toEqual([sheet, [[], []]]);
      expect([sheet, stale(other)] as unknown[]).toEqual([sheet, want]);
    }
  });
});

describe('records and the preview cache', () => {
  test('a records part with no records reads as no records', () => {
    const pkg = open((z) =>
      put(
        z,
        RECORDS,
        text(z, RECORDS)
          .replace(/<r>.*<\/r>/, '')
          .replace('count="3"', 'count="0"')
      )
    );
    expect(readPivotCacheRecords(pkg, CACHE)).toEqual({ ok: true, records: [] });
  });

  test('a kept preview is charged with the parts and the list entries that it holds', async () => {
    const { previewWeight } = await import('../pivot/pivot-preview.ts');
    const pkg = open();
    const preview = pivotTablePreview(pkg);
    const parts = [
      ...preview.tables.map((t) => t.partName),
      ...preview.caches.map((c) => c.partName),
    ];
    // The stored bytes of the parts, and 32 for each list entry that the result builds.
    const bytes = parts.reduce((n, p) => n + (storedBytes(pkg, p) ?? 1), 0);
    const entries =
      1 +
      preview.tables.reduce(
        (n, t) =>
          n +
          1 +
          t.problems.length +
          t.stale.length +
          t.unread.length +
          t.fields.rows.length +
          t.fields.cols.length +
          t.fields.pages.length +
          t.fields.values.length,
        0
      ) +
      preview.caches.reduce((n, c) => n + 1 + c.cacheIds.length, 0);
    expect(previewWeight(pkg, preview)).toBe(bytes + 32 * entries);
    expect(pivotTablePreview(pkg)).toBe(preview);
  });
});
