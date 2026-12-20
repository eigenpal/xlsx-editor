// Regression controls for the report preview (change `workbook-pivot-tables`, tasks 1.3 and 1.4):
// an `@invalid` flag on any related cache part, values inside `mc:AlternateContent`, the cost of
// repeated cache ids, owner sheets that the workbook relationship does not identify (ECMA-376
// Part 1, 12.3.24), sheet names compared without case, and the weight of a kept result.

import { beforeEach, describe, expect, test } from 'bun:test';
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
import {
  pivotOutputOwner,
  pivotTablePreview,
  previewWeight,
  previewWithBudget,
} from '../pivot/pivot-preview.ts';
import { pivotCacheInvalidations } from '../pivot/pivot-invalidation.ts';
import { pivotTableLinks } from '../pivot/pivot-rels.ts';
import { workbookIndex } from '../workbook/workbook-index.ts';
import { encodeXstring } from '../workbook/xstring.ts';
import { pivotWorkTestRecorder } from '../pivot/pivot-work.ts';

const work = pivotWorkTestRecorder();
beforeEach(() => work.reset());

const CACHE = '/xl/pivotCache/pivotCacheDefinition1.xml';
const CACHE2 = '/xl/pivotCache/pivotCacheDefinition2.xml';
const REPORT_RELS = '/xl/pivotTables/_rels/pivotTable1.xml.rels';
const WORKBOOK = '/xl/workbook.xml';
const WORKBOOK_RELS = '/xl/_rels/workbook.xml.rels';
const TYPES = '/[Content_Types].xml';
const DATA = '/xl/worksheets/sheet1.xml';
const REPORT_SHEET = '/xl/worksheets/sheet2.xml';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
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
const rel = (id: string, type: string, target: string) =>
  `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`;
const addRel = (z: Zip, name: string, xml: string) =>
  replace(z, name, '</Relationships>', `${xml}</Relationships>`);

function open(edit: (z: Zip) => void = () => undefined, base = buildPivotWorkbook()): XlsxPackage {
  const zip = readZip(base);
  if (!zip.ok) throw new Error(zip.reason);
  const z: Zip = new Map(zip.entries);
  edit(z);
  const read = readXlsx(writeZip(z));
  if (!read.ok) throw new Error(read.error.reason);
  return read.pkg;
}

function afterOps(pkg: XlsxPackage, ops: readonly WorkbookOp[]): unknown[] {
  const store = new WorkbookDocumentStore(pkg);
  const result = store.transact(ops);
  if (!result.ok) throw new Error(result.rejection.code);
  return pivotTablePreview(store.package, { opened: pkg }).tables.map((t) => [t.name, t.stale]);
}

describe('an invalid flag on any related cache part', () => {
  /** Report `Sales` relates to a second cache; `mode` says how it is listed and related. */
  const twoRelated = (mode: 'unlisted' | 'listed' | 'instead', invalid: boolean) =>
    open((z) => {
      put(
        z,
        CACHE2,
        text(z, CACHE)
          .replace(' r:id="rId1"', invalid ? ' invalid="1"' : '')
          .replace('sheet="Data"', 'sheet="Report"')
      );
      replace(
        z,
        TYPES,
        '</Types>',
        `<Override PartName="${CACHE2}" ContentType="${PIVOT_CONTENT_TYPE.cache}"/></Types>`
      );
      if (mode !== 'unlisted') {
        addRel(
          z,
          WORKBOOK_RELS,
          rel('rIdX2', PIVOT_REL.cache, 'pivotCache/pivotCacheDefinition2.xml')
        );
        replace(
          z,
          WORKBOOK,
          '</pivotCaches>',
          '<pivotCache cacheId="6" r:id="rIdX2"/></pivotCaches>'
        );
      }
      if (mode === 'instead')
        replace(z, REPORT_RELS, 'pivotCacheDefinition1.xml', 'pivotCacheDefinition2.xml');
      const other = mode === 'instead' ? 1 : 2;
      addRel(
        z,
        REPORT_RELS,
        rel('rId2', PIVOT_REL.cache, `../pivotCache/pivotCacheDefinition${other}.xml`)
      );
    });

  test('the flag marks the report stale however the second part is listed or ordered', () => {
    for (const mode of ['unlisted', 'listed', 'instead'] as const) {
      const sales = pivotTablePreview(twoRelated(mode, true)).tables[0]!;
      expect([mode, sales.state, sales.stale, sales.problems.map((p) => p.code)]).toEqual([
        mode,
        'stale',
        ['cache-invalid'],
        ['ambiguous-cache'],
      ]);
    }
  });

  test('the control: with no flag the report is unverified, and each related part counts it', () => {
    const preview = pivotTablePreview(twoRelated('listed', false));
    expect(preview.tables[0]).toMatchObject({ state: 'unverified', stale: [] });
    expect(preview.caches.map((c) => [c.partName, c.reports])).toEqual([
      [CACHE, 2],
      [CACHE2, 1],
    ]);
  });
});

describe('values inside mc:AlternateContent', () => {
  const wrap = (inner: string) =>
    `<mc:AlternateContent xmlns:mc="${MC}"><mc:Fallback>${inner}</mc:Fallback></mc:AlternateContent>`;

  test('a wrapped source value: clearing it marks both reports source-edited', () => {
    const pkg = open((z) => replace(z, DATA, '<v>10</v>', wrap('<v>10</v>')));
    const before = pivotTablePreview(pkg).tables;
    expect(before.map((t) => [t.storedCells, t.state])).toEqual([
      [17, 'unverified'],
      [2, 'unverified'],
    ]);
    expect(afterOps(pkg, [{ op: 'clearValues', sheet: 'Data', ref: 'C2' }])).toEqual([
      ['Sales', ['source-edited']],
      ['Filtered', ['source-edited']],
    ]);
  });

  test('a wrapped output value is not counted: the report is unavailable, and a clear is seen', () => {
    const pkg = open((z) => replace(z, REPORT_SHEET, '<v>60</v>', wrap('<v>60</v>')));
    const sales = pivotTablePreview(pkg).tables[0]!;
    expect([sales.storedCells, sales.state, sales.problems]).toEqual([
      16,
      'unavailable',
      [{ code: 'wrapped-output' }],
    ]);
    expect(afterOps(pkg, [{ op: 'clearValues', sheet: 'Report', ref: 'D7' }])).toEqual([
      ['Sales', ['output-edited']],
      ['Filtered', []],
    ]);
  });

  test('other-namespace content with no result inside holds no stored output (Part 3, 9.2, 9.3)', () => {
    const ignorable = ` xmlns:mc="${MC}" xmlns:u="urn:example:note" mc:Ignorable="u"`;
    const choice = (inner: string) =>
      `<mc:AlternateContent><mc:Choice Requires="u">${inner}</mc:Choice><mc:Fallback>${inner}</mc:Fallback></mc:AlternateContent>`;
    const cases = [
      ['no content', '', 16, 'unverified', []],
      ['ignorable note', '<u:note/>', 16, 'unverified', []],
      ['empty choice and fallback', choice(''), 16, 'unverified', []],
      ['value in choice and fallback', choice('<v>60</v>'), 16, 'unavailable', ['wrapped-output']],
      [
        'deep wrapped formula',
        `<u:a><u:b><f>1</f></u:b></u:a>`,
        16,
        'unavailable',
        ['wrapped-output'],
      ],
      ['direct value', '<v>60</v>', 17, 'unverified', []],
    ] as const;
    for (const [label, content, count, state, codes] of cases) {
      const pkg = open((z) => {
        const was = text(z, REPORT_SHEET);
        const now = was.replace(
          /<c r="D7"([^>]*)>(.*?)<\/c>/,
          (_, attrs: string) => `<c r="D7"${attrs}${ignorable}>${content}</c>`
        );
        if (now === was) throw new Error('no cell D7');
        put(z, REPORT_SHEET, now);
      });
      const sales = pivotTablePreview(pkg).tables[0]!;
      const got: unknown[] = [
        label,
        sales.storedCells,
        sales.state,
        sales.problems.map((p) => p.code),
      ];
      expect(got).toEqual([label, count, state, codes]);
    }
  });

  test('the control: a wrapped value that the session keeps marks nothing', () => {
    const pkg = open((z) => replace(z, REPORT_SHEET, '<v>60</v>', wrap('<v>60</v>')));
    expect(afterOps(pkg, [{ op: 'clearValues', sheet: 'Report', ref: 'H20' }])).toEqual([
      ['Sales', []],
      ['Filtered', []],
    ]);
  });
});

describe('the cost of repeated cache ids', () => {
  /** `n` reports with cache id 5; the workbook lists `n` entries for the one cache part. */
  const listing = (n: number, mode: 'aliases' | 'duplicates') =>
    open(
      (z) =>
        replace(
          z,
          WORKBOOK,
          '<pivotCache cacheId="5" r:id="rIdX1"/>',
          Array.from(
            { length: n },
            (_, i) => `<pivotCache cacheId="${mode === 'duplicates' ? 5 : 5 + i}" r:id="rIdX1"/>`
          ).join('')
        ),
      buildPivotWorkbook({
        reports: Array.from({ length: n }, (_, i) => ({
          ...SALES,
          name: `T${i}`,
          ref: `A${3 + 6 * i}:D${7 + 6 * i}`,
          output: i === 0 ? SALES.output : undefined,
        })),
      })
    );

  test('each id is summarized once, cold; a warm read does no work', () => {
    for (const n of [4, 16]) {
      for (const mode of ['aliases', 'duplicates'] as const) {
        const pkg = listing(n, mode);
        work.reset();
        const preview = pivotTablePreview(pkg);
        const cold = work.snapshot();
        // One distinct part for id 5, summarized once for all `n` reports.
        expect([n, mode, cold.candidateEntries]).toEqual([n, mode, 1]);
        // 5 relationships of the worked case, and one lookup for each of the `n` entries.
        expect([n, mode, cold.relationshipVisits]).toEqual([n, mode, 5 + n]);
        expect(preview.caches[0]!.cacheIds).toEqual(
          mode === 'aliases' ? Array.from({ length: n }, (_, i) => 5 + i) : [5]
        );
        work.reset();
        expect(pivotTablePreview(pkg)).toBe(preview);
        expect(work.snapshot().candidateEntries).toBe(0);
      }
    }
  });

  test('a kept result weighs more with more problems and cache ids', () => {
    const weight = (n: number) => {
      const pkg = open((z) =>
        replace(
          z,
          WORKBOOK,
          '<pivotCache cacheId="5" r:id="rIdX1"/>',
          '<pivotCache cacheId="5" r:id="rIdX1"/>'.repeat(n)
        )
      );
      return previewWeight(pkg, pivotTablePreview(pkg));
    };
    // Each repeat adds one `duplicate-cache-id` problem of 32.
    expect(weight(16) - weight(1)).toBe(15 * 32);
  });
});

describe('owner sheets that the workbook relationship identifies', () => {
  const worksheet = (id: string, target: string) => rel(id, `${REL}/worksheet`, target);

  test('sheet names compare without case', () => {
    const preview = pivotTablePreview(open());
    for (const name of ['Report', 'report', 'REPORT'])
      expect([name, pivotOutputOwner(preview, name, 2, 0)]).toMatchObject([
        name,
        { name: 'Sales' },
      ]);
    expect(pivotOutputOwner(preview, 'Data', 2, 0)).toBeUndefined();
  });

  test('a repeated id or another relationship type gives no certain owner', () => {
    for (const edit of [
      (z: Zip) => addRel(z, WORKBOOK_RELS, worksheet('rId2', 'worksheets/sheet1.xml')),
      (z: Zip) =>
        replace(
          z,
          WORKBOOK_RELS,
          'relationships/worksheet" Target="worksheets/sheet2.xml"',
          'relationships/styles" Target="worksheets/sheet2.xml"'
        ),
    ]) {
      const preview = pivotTablePreview(open(edit));
      expect(preview.tables.map((t) => [t.state, t.problems.map((p) => p.code)])).toEqual([
        ['unavailable', ['ambiguous-sheet']],
        ['unavailable', ['ambiguous-sheet']],
      ]);
      expect(pivotOutputOwner(preview, 'Report', 2, 0)).toBe('ambiguous');
    }
  });

  test('a repeated id that the reader resolves to the other part grants no owner', () => {
    // The first `rId2` names the `Data` part, so no sheet reaches the report parts: the preview
    // lists none and grants no owner. A structure edit is still refused for the pivot parts.
    const pkg = open((z) =>
      replace(
        z,
        WORKBOOK_RELS,
        '<Relationship Id="rId2"',
        `${worksheet('rId2', 'worksheets/sheet1.xml')}<Relationship Id="rId2"`
      )
    );
    const preview = pivotTablePreview(pkg);
    expect(preview.tables).toEqual([]);
    expect(pivotOutputOwner(preview, 'Report', 2, 0)).toBeUndefined();
    const store = new WorkbookDocumentStore(pkg);
    const result = store.transact([{ op: 'insertRows', sheet: 'Data', start: 1, count: 1 }]);
    expect(result.ok ? 'ok' : result.rejection.about?.kind).toBe('pivot-table');
  });

  test('a source on a sheet whose relationship is not certain is uncertain', () => {
    const pkg = open((z) => addRel(z, WORKBOOK_RELS, worksheet('rId1', 'worksheets/sheet2.xml')));
    expect(pivotTablePreview(pkg).caches[0]!.definition!.source.availability).toBe('uncertain');
  });
});

describe('source sheet names are decoded on both sides (ST_Xstring, 22.9.2.19)', () => {
  /** The workbook writes the sheets and the cache source with `encodeXstring` of each name. */
  const escaped = (data: string, report: string, source = data) =>
    open((z) => {
      replace(z, WORKBOOK, 'name="Data"', `name="${encodeXstring(data)}"`);
      replace(z, WORKBOOK, 'name="Report"', `name="${encodeXstring(report)}"`);
      replace(z, CACHE, 'sheet="Data"', `sheet="${encodeXstring(source)}"`);
    });

  const cases = [
    ['plain', 'Data', 'Report'],
    ['an escape-like name', 'Data_x0041_', 'Report'],
    ['a report name equal to the written source name', 'Data_x005F_x0041_', 'Data_x0041_'],
  ] as const;

  test('the source resolves to the decoded sheet, and a clear there is source-edited', () => {
    for (const [label, data, report] of cases) {
      const pkg = escaped(data, report);
      const source = pivotTablePreview(pkg).caches[0]!.definition!.source;
      expect([label, source.sheet, source.availability]).toEqual([label, data, 'workbook']);
      const store = new WorkbookDocumentStore(pkg);
      const result = store.transact([{ op: 'clearValues', sheet: encodeXstring(data), ref: 'C2' }]);
      expect(result.ok).toBe(true);
      const saved = readXlsx(saveXlsx(store.package));
      if (!saved.ok) throw new Error(saved.error.reason);
      for (const pkgNow of [store.package, saved.pkg]) {
        const got: unknown[] = [
          label,
          pivotTablePreview(pkgNow, { opened: pkg }).tables.map((t) => [t.name, t.state, t.stale]),
        ];
        expect(got).toEqual([
          label,
          [
            ['Sales', 'stale', ['source-edited']],
            ['Filtered', 'stale', ['source-edited']],
          ],
        ]);
      }
    }
  });

  test('the control: a clear on the other sheet is not a source edit', () => {
    const [, data, report] = cases[2];
    const pkg = escaped(data, report);
    const store = new WorkbookDocumentStore(pkg);
    expect(
      store.transact([{ op: 'clearValues', sheet: encodeXstring(report), ref: 'H20' }]).ok
    ).toBe(true);
    expect(
      pivotTablePreview(store.package, { opened: pkg }).tables.map((t) => [t.name, t.stale])
    ).toEqual([
      ['Sales', []],
      ['Filtered', []],
    ]);
  });

  test('two sheets with one decoded name leave the source uncertain', () => {
    // `Data_x0041_` as the file writes it decodes to `DataA`, the name of the other sheet.
    const pkg = open((z) => {
      replace(z, WORKBOOK, 'name="Data"', 'name="DataA"');
      replace(z, WORKBOOK, 'name="Report"', 'name="Data_x0041_"');
      replace(z, CACHE, 'sheet="Data"', 'sheet="DataA"');
    });
    const preview = pivotTablePreview(pkg);
    expect(preview.caches[0]!.definition!.source.availability).toBe('uncertain');
    for (const name of ['DataA', 'Data_x0041_']) {
      expect(pivotOutputOwner(preview, name, 2, 0)).toBe('ambiguous');
    }
    const distinct = pivotTablePreview(escaped('DataA', 'Data_x0041_'));
    expect(pivotOutputOwner(distinct, 'DataA', 2, 0)).toBeUndefined();
    expect(pivotOutputOwner(distinct, 'Data_x005F_x0041_', 2, 0)).toMatchObject({ name: 'Sales' });
  });

  test('the decoded names are built once for each index', () => {
    const pkg = escaped('Data_x005F_x0041_', 'Data_x0041_');
    work.reset();
    pivotTablePreview(pkg);
    expect(work.snapshot().sheetNamesDecoded).toBe(2);
    work.reset();
    previewWithBudget(pkg, undefined, 1_000_000 - 1);
    expect(work.snapshot().sheetNamesDecoded).toBe(0);
  });
});

describe('sheets that name one worksheet part', () => {
  /** `n` reports on the report sheet, and `aliases - 1` more sheets that name its part. */
  const aliased = (n: number, aliases: number) =>
    open(
      (z) =>
        replace(
          z,
          WORKBOOK,
          '</sheets>',
          Array.from(
            { length: aliases - 1 },
            (_, i) => `<sheet name="Other${i}" sheetId="${3 + i}" r:id="rId2"/>`
          ).join('') + '</sheets>'
        ),
      buildPivotWorkbook({
        reports: Array.from({ length: n }, (_, i) => ({
          ...SALES,
          name: `Table${i}`,
          ref: `A${3 + 6 * i}:D${7 + 6 * i}`,
          output: i === 0 ? SALES.output : undefined,
        })),
      })
    );

  test('comparing reparsed content reads each distinct sheet part once across aliases', () => {
    for (const aliases of [1, 16, 64]) {
      const opened = aliased(16, aliases);
      const reparsed = aliased(16, aliases);
      let reads = 0;
      const parts = new Map(reparsed.parts);
      const get = parts.get.bind(parts);
      parts.get = (name) => {
        if (name === REPORT_SHEET) reads += 1;
        return get(name);
      };
      const pkg = { ...reparsed, parts };
      workbookIndex(pkg);
      reads = 0;
      expect(pivotCacheInvalidations(pkg, opened)).toEqual([]);
      expect(reads).toBe(1);
    }
  });

  test('the save and structure checks visit each relationship once across duplicate sheets', () => {
    for (const n of [1, 16, 64]) {
      const pkg = aliased(n, n);
      const index = workbookIndex(pkg)!;
      for (const scope of ['all', 'worksheets'] as const) {
        const links = [...pivotTableLinks(pkg, index, scope)];
        expect(links).toHaveLength(n);
        expect(new Set(links.map(({ rel }) => rel.target)).size).toBe(n);
        expect(links.every(({ sheet }) => sheet.name === 'Report')).toBe(true);
      }
    }
  });

  test('the relationships of a part are read once, and every report on it is shared', () => {
    const counts: unknown[] = [];
    for (const n of [4, 16]) {
      for (const aliases of [1, n]) {
        const pkg = aliased(n, aliases);
        work.reset();
        const preview = pivotTablePreview(pkg);
        const codes = preview.tables.map((t) =>
          t.problems
            .map((p) => p.code)
            .sort()
            .join(',')
        );
        counts.push([n, aliases, work.snapshot().ownerPartsRead, preview.tables.length]);
        expect(new Set(codes)).toEqual(
          new Set([aliases === 1 ? '' : 'ambiguous-sheet,shared-part'])
        );
        if (aliases > 1) expect(pivotOutputOwner(preview, 'Report', 2, 0)).toBe('ambiguous');
      }
    }
    expect(counts).toEqual([
      [4, 1, 2, 4],
      [4, 4, 2, 4],
      [16, 1, 2, 16],
      [16, 16, 2, 16],
    ]);
  });
});

describe('formula ranges compared with source boxes', () => {
  /** `n` reports, each with its own cache whose source is a distinct box of `Data`, which
   * holds `n` array formula ranges that meet no box. The workbook asks for a full calculation. */
  const ranged = (n: number, far = false) =>
    open(
      (z) => {
        const listing: string[] = [];
        for (let i = 1; i <= n; i += 1) {
          listing.push(`<pivotCache cacheId="${i + 4}" r:id="rIdX${i}"/>`);
          if (i === 1) continue;
          const name = `pivotCache/pivotCacheDefinition${i}.xml`;
          put(
            z,
            `/xl/${name}`,
            text(z, CACHE)
              .replace(' r:id="rId1"', '')
              .replace('A1:C4', `A${n + 10 + 4 * i}:C${n + 13 + 4 * i}`)
          );
          addRel(z, WORKBOOK_RELS, rel(`rIdX${i}`, PIVOT_REL.cache, name));
          replace(
            z,
            TYPES,
            '</Types>',
            `<Override PartName="/xl/${name}" ContentType="${PIVOT_CONTENT_TYPE.cache}"/></Types>`
          );
          replace(
            z,
            `/xl/pivotTables/_rels/pivotTable${i}.xml.rels`,
            'pivotCacheDefinition1.xml',
            `pivotCacheDefinition${i}.xml`
          );
        }
        replace(z, WORKBOOK, '<pivotCache cacheId="5" r:id="rIdX1"/>', listing.join(''));
        replace(z, WORKBOOK, '<calcPr ', '<calcPr fullCalcOnLoad="1" ');
        const rows = Array.from(
          { length: n },
          (_, i) =>
            `<row r="${i + 5}"><c r="G${i + 5}"><f t="array" ref="G${i + 5}:H${i + 5}">1</f><v>1</v></c></row>`
        );
        // A formula range below every box widens the bounds of the ranges over all the boxes.
        if (far)
          rows.push('<row r="500"><c r="A500"><f t="array" ref="A500">1</f><v>1</v></c></row>');
        replace(z, DATA, '</sheetData>', rows.join('') + '</sheetData>');
      },
      buildPivotWorkbook({
        reports: Array.from({ length: n }, (_, i) => ({
          ...SALES,
          name: `Table${i}`,
          ref: `A${3 + 6 * i}:D${7 + 6 * i}`,
          cacheId: i + 5,
          output: i === 0 ? SALES.output : undefined,
        })),
      })
    );

  test('each comparison is charged, and a budget that ends counts as a formula', () => {
    const counts: unknown[] = [];
    for (const n of [4, 16]) {
      for (const far of [false, true]) {
        const pkg = ranged(n, far);
        work.reset();
        const preview = pivotTablePreview(pkg);
        counts.push([n, far, work.snapshot().rangeComparisons]);
        expect(preview.tables.every((t) => !t.stale.includes('source-formula'))).toBe(true);
      }
    }
    // Boxes outside the bounds of the ranges cost nothing. Inside the bounds, at most one
    // comparison for each formula range and each distinct source box, charged to the budget.
    expect(counts).toEqual([
      [4, false, 0],
      [4, true, 15],
      [16, false, 0],
      [16, true, 255],
    ]);
    // A budget too small for the comparisons leaves each unknown source a formula source.
    const pkg = ranged(16, true);
    work.reset();
    const small = previewWithBudget(pkg, undefined, 60);
    expect(work.snapshot().rangeComparisons).toBeLessThanOrEqual(60);
    expect(small.tables.some((t) => t.stale.includes('source-formula'))).toBe(true);
  });
});
