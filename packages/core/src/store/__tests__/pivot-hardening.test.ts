// Regression controls for the report preview (change `workbook-pivot-tables`, tasks 1.3 and 1.4):
// records bound to their own package, stored byte caps, content types, owner certainty, cache
// relationships, source resolution, lexical forms, `ST_Xstring` escapes (ECMA-376 Part 1,
// 22.9.2.19), source formulas, scale bounds, and the structural refusal for a pivot table whose
// owner the editor cannot resolve. Each case edits the synthetic worked case at the zip level, so
// the damage is the only difference from a valid workbook.

import { beforeEach, describe, expect, test } from 'bun:test';
import { readZip, writeZip } from '@eigenpal/ooxml-core';
import {
  buildPivotWorkbook,
  PIVOT_CONTENT_TYPE,
  PIVOT_REL,
  SALES,
  type PivotReportSpec,
} from '../../../../../scripts/fixtures/pivot-report-cases.ts';
import { readXlsx, WorkbookDocumentStore, type WorkbookOp, type XlsxPackage } from '../index.ts';
import { BoundedWeakCache } from '../pivot/pivot-memo.ts';
import { pivotOutputOwner, pivotTablePreview, previewWithBudget } from '../pivot/pivot-preview.ts';
import { readPivotCacheRecords } from '../pivot/pivot-records.ts';
import { pivotWorkTestRecorder } from '../pivot/pivot-work.ts';

const work = pivotWorkTestRecorder();
beforeEach(() => work.reset());

const CACHE = '/xl/pivotCache/pivotCacheDefinition1.xml';
const RECORDS = '/xl/pivotCache/pivotCacheRecords1.xml';
const REPORT = '/xl/pivotTables/pivotTable1.xml';
const REPORT_RELS = '/xl/pivotTables/_rels/pivotTable1.xml.rels';
const CACHE_RELS = '/xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels';
const WORKBOOK = '/xl/workbook.xml';
const WORKBOOK_RELS = '/xl/_rels/workbook.xml.rels';
const TYPES = '/[Content_Types].xml';
const DATA = '/xl/worksheets/sheet1.xml';
const REPORT_SHEET = '/xl/worksheets/sheet2.xml';
const DATA_RELS = '/xl/worksheets/_rels/sheet1.xml.rels';
const REPORT_SHEET_RELS = '/xl/worksheets/_rels/sheet2.xml.rels';
const WORKSHEET_REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet';

type Zip = Map<string, Uint8Array>;
const text = (z: Zip, name: string) => new TextDecoder().decode(z.get(name)!);
const put = (z: Zip, name: string, value: string) => z.set(name, new TextEncoder().encode(value));
function replace(z: Zip, name: string, from: string, to: string) {
  const was = text(z, name);
  if (was.split(from).length !== 2) throw new Error(`${from} is not once in ${name}`);
  put(z, name, was.replace(from, to));
}
const rel = (id: string, type: string, target: string) =>
  `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`;
const addRel = (z: Zip, name: string, xml: string) =>
  replace(z, name, '</Relationships>', `${xml}</Relationships>`);
const relsPart = (body: string) =>
  `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body}</Relationships>`;

/** The case `base` (the worked case by default) with `edit` applied to its zip entries. */
function edited(edit: (z: Zip) => void, base: Uint8Array = buildPivotWorkbook()): Uint8Array {
  const zip = readZip(base);
  if (!zip.ok) throw new Error(zip.reason);
  const z: Zip = new Map(zip.entries);
  edit(z);
  return writeZip(z);
}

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

const codes = (pkg: XlsxPackage) =>
  pivotTablePreview(pkg).tables.map((t) => t.problems.map((p) => p.code));

describe('records come from the package that holds them', () => {
  test('two revisions with other labels and amounts each read their own records', () => {
    const a = open(buildPivotWorkbook());
    const b = open(
      edited((z) => {
        replace(z, CACHE, 'v="East"', 'v="North"');
        replace(z, RECORDS, '<n v="10"/>', '<n v="88"/>');
      })
    );
    const first = (pkg: XlsxPackage) => {
      const read = readPivotCacheRecords(pkg, CACHE);
      if (!read.ok) throw new Error(read.reason);
      return read.records[0];
    };
    // Each read resolves the definition in its own package: no item of one reaches the other.
    for (let i = 0; i < 2; i += 1) {
      expect(first(a)).toEqual([
        { kind: 'string', value: 'East' },
        { kind: 'string', value: 'A' },
        { kind: 'number', value: 10 },
      ]);
      expect(first(b)).toEqual([
        { kind: 'string', value: 'North' },
        { kind: 'string', value: 'A' },
        { kind: 'number', value: 88 },
      ]);
    }
    expect(readPivotCacheRecords(a, '/xl/none.xml')).toEqual({ ok: false, reason: 'no-cache' });
    expect(readPivotCacheRecords(a, REPORT)).toEqual({ ok: false, reason: 'no-cache' });
  });

  test('records and items are frozen, so a caller cannot change the next read', () => {
    const pkg = open(buildPivotWorkbook());
    const read = readPivotCacheRecords(pkg, CACHE);
    if (!read.ok) throw new Error(read.reason);
    expect(() => {
      (read.records[0]![0] as { value: string }).value = 'POISON';
    }).toThrow();
    expect(() => (read.records as unknown[]).push([])).toThrow();
    const items = pivotTablePreview(pkg).caches[0]!.definition!.fields[0]!.items;
    expect(() => (items as unknown[]).push({ kind: 'missing' })).toThrow();
    const again = readPivotCacheRecords(pkg, CACHE);
    expect(again.ok && again.records[0]![0]).toEqual({ kind: 'string', value: 'East' });
    expect(again.ok && again.records.length).toBe(3);
  });
});

describe('stored byte caps and content types', () => {
  test('a UTF-16 records part is capped by its stored bytes, not its decoded length', () => {
    let stored = 0;
    const pkg = open(
      edited((z) => {
        const xml = text(z, RECORDS).replace('encoding="UTF-8"', 'encoding="UTF-16"');
        const bytes = new Uint8Array(Buffer.from(`\uFEFF${xml}`, 'utf16le'));
        stored = bytes.length;
        z.set(RECORDS, bytes);
      })
    );
    expect(readPivotCacheRecords(pkg, CACHE, { maxRecords: 10, maxBytes: stored - 1 })).toEqual({
      ok: false,
      reason: 'past-limit',
    });
    const read = readPivotCacheRecords(pkg, CACHE, { maxRecords: 10, maxBytes: stored });
    expect(read.ok && read.records.length).toBe(3);
  });

  test('a part under another content type is never read as a pivot part', () => {
    // The package reader models a styles part as XML, so its stored size is not kept.
    const styles = 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml';
    const records = open(edited((z) => replace(z, TYPES, PIVOT_CONTENT_TYPE.records, styles)));
    expect(records.parts.get(RECORDS)?.kind).toBe('xml');
    for (const maxBytes of [1, 16 * 1024 * 1024])
      expect(readPivotCacheRecords(records, CACHE, { maxRecords: 10, maxBytes })).toEqual({
        ok: false,
        reason: 'wrong-type',
      });
    const cache = open(edited((z) => replace(z, TYPES, PIVOT_CONTENT_TYPE.cache, styles)));
    expect(pivotTablePreview(cache).tables[0]!.problems).toContainEqual({
      code: 'unreadable-cache',
      detail: 'wrong-type',
    });
    expect(readPivotCacheRecords(cache, CACHE)).toEqual({ ok: false, reason: 'no-cache' });
  });
});

describe('owner certainty', () => {
  test('a report part that two worksheets relate to has no certain owner on any sheet', () => {
    const pkg = open(
      edited((z) =>
        put(z, DATA_RELS, relsPart(rel('rIdP9', PIVOT_REL.table, '../pivotTables/pivotTable1.xml')))
      )
    );
    const preview = pivotTablePreview(pkg);
    const sales = preview.tables.filter((t) => t.name === 'Sales');
    expect(sales).toHaveLength(1);
    expect(sales[0]).toMatchObject({ state: 'unavailable', storedCells: 0, stale: [] });
    expect(sales[0]!.problems.map((p) => p.code)).toEqual(['shared-part']);
    // A3:D7, 0-based, on both sheets: never a definite owner on either.
    for (const sheet of ['Data', 'Report']) {
      expect(pivotOutputOwner(preview, sheet, 2, 0)).toBe('ambiguous');
      expect(pivotOutputOwner(preview, sheet, 6, 3)).toBe('ambiguous');
    }
    expect(pivotOutputOwner(preview, 'Report', 3, 5)).toMatchObject({ name: 'Filtered' });
    expect(pivotOutputOwner(preview, 'Data', 3, 5)).toBeUndefined();
  });

  test('a coordinate that is not a cell of the grid has no owner', () => {
    const preview = pivotTablePreview(open(buildPivotWorkbook()));
    expect(pivotOutputOwner(preview, 'Report', 2, 0)).toMatchObject({ name: 'Sales' });
    for (const [row, col] of [
      [Number.NaN, 0],
      [2, Number.NaN],
      [2.1, 0],
      [3, 0.5],
      [-1, 0],
      [1_048_576, 0],
      [3, 16_384],
      [Infinity, 0],
    ] as const)
      expect([row, col, pivotOutputOwner(preview, 'Report', row, col)]).toEqual([
        row,
        col,
        undefined,
      ]);
  });

  test('a report part with two locations has none', () => {
    const pkg = open(
      edited((z) =>
        replace(
          z,
          REPORT,
          '<location ',
          '<location ref="H1:H2" firstHeaderRow="0" firstDataRow="0" firstDataCol="0"/><location '
        )
      )
    );
    const preview = pivotTablePreview(pkg);
    expect(preview.tables[0]).toMatchObject({ name: 'Sales', state: 'unavailable' });
    expect(preview.tables[0]!.location).toBeUndefined();
    expect(preview.tables[0]!.problems.map((p) => p.code)).toEqual(['bad-location']);
    expect(pivotOutputOwner(preview, 'Report', 0, 7)).toBeUndefined();
    expect(pivotOutputOwner(preview, 'Report', 2, 0)).toBeUndefined();
  });

  test('a budget that ends before any stored cell is unavailable, never missing', () => {
    const preview = previewWithBudget(open(buildPivotWorkbook()), undefined, 20);
    const filtered = preview.tables.find((t) => t.name === 'Filtered')!;
    expect(filtered).toMatchObject({ state: 'unavailable', storedCells: 0 });
    expect(filtered.problems.map((p) => p.code)).toContain('work-limit');
    expect(preview.tables.some((t) => t.state === 'missing')).toBe(false);
  });
});

describe('cache relationships and sources', () => {
  test('a report part with two cache relationships uses neither', () => {
    const pkg = open(
      edited((z) =>
        addRel(
          z,
          REPORT_RELS,
          rel('rId2', PIVOT_REL.cache, '../pivotCache/pivotCacheDefinition1.xml')
        )
      )
    );
    const sales = pivotTablePreview(pkg).tables[0]!;
    expect(sales.cachePart).toBeUndefined();
    expect(sales.problems.map((p) => p.code)).toEqual(['ambiguous-cache']);
  });

  test('a workbook entry with another relationship type lists no cache part', () => {
    const pkg = open(edited((z) => replace(z, WORKBOOK_RELS, PIVOT_REL.cache, PIVOT_REL.records)));
    expect(pivotTablePreview(pkg).problems).toEqual([{ code: 'unlisted-part', cacheId: 5 }]);
    expect(codes(pkg)).toEqual([['unlisted-cache'], ['unlisted-cache']]);
  });

  test('a worksheet source with a relationship is not resolved by its sheet name', () => {
    // `CT_WorksheetSource/@r:id` (18.10.1.95) names another part than `@sheet` can name, so the
    // source is uncertain, and any edit of the session can have changed it.
    const pkg = open(
      edited((z) => {
        replace(z, CACHE, 'sheet="Data"', 'sheet="Data" r:id="rId9"');
        addRel(z, CACHE_RELS, rel('rId9', WORKSHEET_REL, '../worksheets/sheet2.xml'));
      })
    );
    expect(pivotTablePreview(pkg).caches[0]!.definition!.source.availability).toBe('uncertain');
    const store = new WorkbookDocumentStore(pkg);
    expect(store.transact([num('Report', 'H20', 1)]).ok).toBe(true);
    expect(pivotTablePreview(store.package, { opened: pkg }).tables[0]!.stale).toEqual([
      'source-edited',
    ]);
  });

  test('the workbook relationships are visited once, however many caches it lists', () => {
    const visits = (n: number) => {
      const pkg = open(
        edited((z) => {
          const entries: string[] = [];
          const rels: string[] = [];
          for (let i = 1; i <= n; i += 1) {
            entries.push(`<pivotCache cacheId="${i + 100}" r:id="rIdL${i}"/>`);
            rels.push(rel(`rIdL${i}`, PIVOT_REL.cache, 'pivotCache/pivotCacheDefinition1.xml'));
          }
          replace(z, WORKBOOK, '</pivotCaches>', `${entries.join('')}</pivotCaches>`);
          addRel(z, WORKBOOK_RELS, rels.join(''));
        })
      );
      work.reset();
      pivotTablePreview(pkg);
      return work.snapshot().relationshipVisits;
    };
    // 5 relationships of the worked case and `n` added; 1 entry of the worked case and `n` added.
    expect(visits(4)).toBe(5 + 4 + 1 + 4);
    expect(visits(2000)).toBe(5 + 2000 + 1 + 2000);
  });
});

describe('overlap pairs are bounded', () => {
  const placed = (n: number, ref: (i: number) => string): PivotReportSpec[] =>
    Array.from({ length: n }, (_, i) => ({
      ...SALES,
      name: `R${i}`,
      ref: ref(i),
      output: undefined,
    }));

  test('128 identical placements compare each pair once', () => {
    work.reset();
    const preview = pivotTablePreview(
      open(buildPivotWorkbook({ reports: placed(128, () => 'A3:D7') }))
    );
    expect(work.snapshot().overlapPairs).toBe((128 * 127) / 2);
    for (const t of preview.tables)
      expect(t.problems.filter((p) => p.code === 'overlapping-output')).toHaveLength(1);
  });

  test('reports far apart compare no pair, and past the cap every report is marked', () => {
    work.reset();
    const apart = pivotTablePreview(
      open(buildPivotWorkbook({ reports: placed(128, (i) => `A${i * 10 + 1}:D${i * 10 + 5}`) }))
    );
    expect(work.snapshot().overlapPairs).toBe(0);
    expect(
      apart.tables.every((t) => t.problems.every((p) => p.code !== 'overlapping-output'))
    ).toBe(true);
    work.reset();
    // 500 identical placements have 124,750 pairs, more than the cap of 100,000.
    const many = pivotTablePreview(
      open(buildPivotWorkbook({ reports: placed(500, () => 'A3:D7') }))
    );
    expect(work.snapshot().overlapPairs).toBe(100_000);
    expect(
      many.tables.every(
        (t) => t.problems.filter((p) => p.code === 'overlapping-output').length === 1
      )
    ).toBe(true);
  });
});

describe('bounded caches and reuse', () => {
  test('an edit outside every part of a cache keeps its definition, and reads no cache part', () => {
    const opened = open(buildPivotWorkbook());
    const before = pivotTablePreview(opened).caches[0]!.definition!;
    const store = new WorkbookDocumentStore(opened);
    expect(store.transact([num('Data', 'E9', 1)]).ok).toBe(true);
    work.reset();
    const after = pivotTablePreview(store.package, { opened }).caches[0]!.definition!;
    expect(after).toBe(before);
    expect(after.fields).toBe(before.fields);
    const counts = work.snapshot();
    expect(counts.cachePartsRead).toBe(0);
    expect(counts.tablePartsRead).toBe(0);
  });

  test('the bounded cache keeps its entry and weight limits, and counts each eviction', () => {
    let evicted = 0;
    const cache = new BoundedWeakCache<object, string>(2, 10, () => (evicted += 1));
    const [a, b, c, d] = [{}, {}, {}, {}];
    cache.set(a, 'a', 4);
    cache.set(b, 'b', 4);
    expect(cache.get(a)).toBe('a'); // `a` is now the most recent
    cache.set(c, 'c', 4); // the entry limit evicts `b`
    expect([cache.get(a), cache.get(b), cache.get(c)]).toEqual(['a', undefined, 'c']);
    expect(evicted).toBe(1);
    cache.set(d, 'd', 11); // heavier than the weight limit: not kept, nothing evicted
    expect(cache.get(d)).toBeUndefined();
    expect(evicted).toBe(1);
    cache.set(d, 'd', 7); // the weight limit evicts both older entries
    expect([cache.get(a), cache.get(c), cache.get(d)]).toEqual([undefined, undefined, 'd']);
    expect(evicted).toBe(3);
    expect([cache.size, cache.weight]).toEqual([1, 7]);
  });
});

describe('lexical forms and escapes', () => {
  test('a valid flag, count, and index with spaces, signs, and leading zeros are read', () => {
    // `xsd:boolean`, `xsd:unsignedInt`, and `xsd:int` collapse whitespace, and an integer can have
    // a sign and leading zeros. `00000000001` is valid and has more than ten digits.
    const pkg = open(
      edited((z) => {
        replace(z, CACHE, 'recordCount="3"', 'invalid=" true " recordCount=" +0003 "');
        replace(z, RECORDS, '<r><x v="0"/><x v="0"/>', '<r><x v=" +0000000000000 "/><x v="0"/>');
        replace(z, RECORDS, '<x v="0"/><x v="1"/>', '<x v="00000000000"/><x v="00000000001"/>');
      })
    );
    const definition = pivotTablePreview(pkg).caches[0]!.definition!;
    expect(definition).toMatchObject({ invalid: true, statedRecordCount: 3 });
    expect(pivotTablePreview(pkg).tables.map((t) => t.stale)).toEqual([
      ['cache-invalid'],
      ['cache-invalid'],
    ]);
    const read = readPivotCacheRecords(pkg, CACHE);
    if (!read.ok) throw new Error(read.reason);
    expect(
      read.records.map((r) => r.slice(0, 2).map((i) => ('value' in i ? i.value : i.kind)))
    ).toEqual([
      ['East', 'A'],
      ['East', 'B'],
      ['West', 'A'],
    ]);
  });

  test('a damaged invalid flag is not known to be false, so the output is stale', () => {
    const staleOf = (flag: string) =>
      pivotTablePreview(
        open(
          edited((z) => replace(z, CACHE, 'recordCount="3"', `invalid="${flag}" recordCount="3"`))
        )
      ).tables[0]!.stale;
    for (const flag of ['yes', '', '2'])
      expect([flag, staleOf(flag)]).toEqual([flag, ['cache-invalid']]);
    for (const flag of [' false ', '0']) expect([flag, staleOf(flag)]).toEqual([flag, []]);
  });

  test('ST_Xstring escapes are decoded, and a damaged date is invalid', () => {
    const fields =
      '<cacheField name="Re_x0067_ion" numFmtId="0"><sharedItems count="2"><s v="X_x0009_Y"/><s v="_x005F_x0041_"/></sharedItems></cacheField>' +
      '<cacheField name="When" numFmtId="0"><sharedItems/></cacheField>' +
      '<cacheField name="Flag" numFmtId="0"><sharedItems/></cacheField>';
    const pkg = open(
      buildPivotWorkbook({
        cache: {
          fieldsXml: fields,
          recordsXml:
            '<r><x v="0"/><d v="not-a-date"/><b v=" true "/></r>' +
            '<r><x v="1"/><d v=" 2026-01-02T03:04:05Z "/><e v="#N_x002F_A"/></r>' +
            '<r><x v="0"/><d v="2026-13-02T03:04:05"/><b v="yes"/></r>',
        },
      })
    );
    expect(pivotTablePreview(pkg).caches[0]!.definition!.fields[0]).toEqual({
      name: 'Region',
      items: [
        { kind: 'string', value: 'X\tY' },
        { kind: 'string', value: '_x0041_' },
      ],
    });
    expect(readPivotCacheRecords(pkg, CACHE)).toEqual({
      ok: true,
      records: [
        [{ kind: 'string', value: 'X\tY' }, { kind: 'invalid' }, { kind: 'boolean', value: true }],
        [
          { kind: 'string', value: '_x0041_' },
          { kind: 'date', value: '2026-01-02T03:04:05Z' },
          { kind: 'error', value: '#N/A' },
        ],
        [{ kind: 'string', value: 'X\tY' }, { kind: 'invalid' }, { kind: 'invalid' }],
      ],
    });
  });
});

describe('a source formula whose result can have changed', () => {
  /** The worked case with `Data!C2` as a formula over `E9` of `sheet`, which holds 9. */
  const formulaCase = (sheet: 'Data' | 'Report', calc = 'calcId="191029"') =>
    edited((z) => {
      const f = sheet === 'Report' ? 'Report!E9+1' : 'E9+1';
      replace(z, DATA, '<c r="C2"><v>10</v></c>', `<c r="C2"><f>${f}</f><v>10</v></c>`);
      replace(
        z,
        sheet === 'Data' ? DATA : REPORT_SHEET,
        '</sheetData>',
        '<row r="9"><c r="E9"><v>9</v></c></row></sheetData>'
      );
      replace(z, WORKBOOK, 'calcId="191029"', calc);
    });

  for (const sheet of ['Data', 'Report'] as const)
    test(`an edit of a precedent on ${sheet} marks both reports stale, and evaluates nothing`, () => {
      const opened = open(formulaCase(sheet));
      expect(pivotTablePreview(opened).tables.map((t) => t.state)).toEqual([
        'unverified',
        'unverified',
      ]);
      const store = new WorkbookDocumentStore(opened);
      expect(store.transact([num(sheet, 'E9', 24)]).ok).toBe(true);
      expect(
        pivotTablePreview(store.package, { opened }).tables.map((t) => [t.name, t.state, t.stale])
      ).toEqual([
        ['Sales', 'stale', ['source-formula']],
        ['Filtered', 'stale', ['source-formula']],
      ]);
    });

  test('a stored fullCalcOnLoad over a source formula is stale on open', () => {
    const pkg = open(formulaCase('Data', 'calcId="191029" fullCalcOnLoad="1"'));
    expect(pivotTablePreview(pkg).tables.map((t) => t.stale)).toEqual([
      ['source-formula'],
      ['source-formula'],
    ]);
  });

  test('fullCalcOnLoad over a source with no formula marks nothing', () => {
    const pkg = open(
      edited((z) => replace(z, WORKBOOK, 'calcId="191029"', 'calcId="191029" fullCalcOnLoad="1"'))
    );
    expect(pivotTablePreview(pkg).tables.map((t) => t.stale)).toEqual([[], []]);
  });

  test('an edit outside a source with no formula marks nothing', () => {
    const opened = open(buildPivotWorkbook());
    const store = new WorkbookDocumentStore(opened);
    expect(store.transact([num('Report', 'H20', 1)]).ok).toBe(true);
    expect(pivotTablePreview(store.package, { opened }).tables.map((t) => t.state)).toEqual([
      'unverified',
      'unverified',
    ]);
  });
});

describe('structural refusal for a pivot table whose owner is not resolved', () => {
  /** One report part, related from `Report`, with no cache part and no workbook cache entry. */
  const bare = () =>
    buildPivotWorkbook({
      reports: [{ ...SALES, noCacheRelationship: true }],
      cache: { records: 'absent' },
      noCachePart: true,
    });
  const untype = (z: Zip) =>
    replace(
      z,
      TYPES,
      `<Override PartName="${REPORT}" ContentType="${PIVOT_CONTENT_TYPE.table}"/>`,
      ''
    );
  const insert: WorkbookOp = { op: 'insertRows', sheet: 'Data', start: 1, count: 1 };

  const refusal = (bytes: Uint8Array, ops: readonly WorkbookOp[]) => {
    const pkg = open(bytes);
    const store = new WorkbookDocumentStore(pkg);
    const result = store.transact(ops);
    return result.ok
      ? 'ok'
      : {
          code: result.rejection.code,
          kind: result.rejection.about?.kind,
          same: store.package === pkg,
        };
  };

  for (const [name, edit] of [
    ['a report part under the generic XML type', untype],
    [
      'a malformed report part under the generic XML type',
      (z: Zip) => {
        untype(z);
        put(z, REPORT, '<pivotTableDefinition');
      },
    ],
    [
      'a report relationship whose target is not in the package',
      (z: Zip) => {
        untype(z);
        z.delete(REPORT);
      },
    ],
  ] as const)
    test(`${name} refuses a row insert on Data`, () => {
      expect(refusal(edited(edit, bare()), [insert])).toEqual({
        code: 'structure-blocked',
        kind: 'pivot-table',
        same: true,
      });
    });

  test('the control: the same workbook with no report relationship allows the insert', () => {
    const bytes = edited((z) => {
      untype(z);
      z.delete(REPORT);
      z.delete(REPORT_SHEET_RELS);
    }, bare());
    expect(refusal(bytes, [insert])).toBe('ok');
  });

  test('an added sheet refuses a rename while a report relationship cannot be read', () => {
    const add: WorkbookOp = { op: 'addSheet', name: 'New', index: 2 };
    const rename: WorkbookOp = { op: 'renameSheet', sheet: 'New', name: 'Other' };
    const dangling = edited((z) => {
      untype(z);
      z.delete(REPORT);
    }, bare());
    expect(refusal(dangling, [add, rename])).toMatchObject({ code: 'structure-blocked' });
    // An untyped report part is read as text: one that names the added sheet refuses.
    const naming = edited((z) => {
      untype(z);
      replace(z, REPORT, 'name="Sales"', 'name="New"');
    }, bare());
    expect(refusal(naming, [add, rename])).toMatchObject({ code: 'structure-blocked' });
    const silent = edited(untype, bare());
    expect(refusal(silent, [add, rename])).toBe('ok');
  });
});
