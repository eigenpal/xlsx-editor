// Regression controls for the report preview (change `workbook-pivot-tables`, tasks 1.3 and 1.4):
// frozen results, cache bindings, repeated sources and relationship ids, full calculation
// requests (ECMA-376 Part 1, 18.2.2 and 18.3.1.79), `xsd:dateTime` values of `x:d` (18.10.1.21),
// lists whose positions are not certain, content types that change under a cached part, the
// work of the shared workbook facts, and an opened package that the collector cleared. Each case
// edits the synthetic worked case at the zip level, so the change is the only difference.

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
import { xsDateTime } from '../pivot/pivot-lexical.ts';
import { pivotOutputOwner, pivotTablePreview } from '../pivot/pivot-preview.ts';
import { readPivotCacheRecords } from '../pivot/pivot-records.ts';
import { pivotWorkTestRecorder } from '../pivot/pivot-work.ts';

const work = pivotWorkTestRecorder();
beforeEach(() => work.reset());

const CACHE = '/xl/pivotCache/pivotCacheDefinition1.xml';
const CACHE2 = '/xl/pivotCache/pivotCacheDefinition2.xml';
const RECORDS = '/xl/pivotCache/pivotCacheRecords1.xml';
const REPORT = '/xl/pivotTables/pivotTable1.xml';
const REPORT_RELS = '/xl/pivotTables/_rels/pivotTable1.xml.rels';
const CACHE_RELS = '/xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels';
const WORKBOOK = '/xl/workbook.xml';
const WORKBOOK_RELS = '/xl/_rels/workbook.xml.rels';
const TYPES = '/[Content_Types].xml';
const DATA = '/xl/worksheets/sheet1.xml';
const REPORT_SHEET = '/xl/worksheets/sheet2.xml';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const WORKSHEET_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';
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
const override = (part: string, type: string) =>
  `<Override PartName="${part}" ContentType="${type}"/>`;
const addType = (z: Zip, part: string, type: string) =>
  replace(z, TYPES, '</Types>', `${override(part, type)}</Types>`);

function edited(edit: (z: Zip) => void, base: Uint8Array = buildPivotWorkbook()): Uint8Array {
  const zip = readZip(base);
  if (!zip.ok) throw new Error(zip.reason);
  const z: Zip = new Map(zip.entries);
  edit(z);
  return writeZip(z);
}

function open(bytes: Uint8Array = buildPivotWorkbook()): XlsxPackage {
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

/** The states after `op` in a session over `pkg`, with the opened package passed. */
function afterEdit(pkg: XlsxPackage, op: WorkbookOp = num('Data', 'C2', 25)): unknown[] {
  const store = new WorkbookDocumentStore(pkg);
  const result = store.transact([op]);
  if (!result.ok) throw new Error(result.rejection.code);
  return pivotTablePreview(store.package, { opened: pkg }).tables.map((t) => [
    t.name,
    t.state,
    t.stale,
  ]);
}

const staleOf = (pkg: XlsxPackage): unknown[] => pivotTablePreview(pkg).tables.map((t) => t.stale);
const BOTH_EDITED = [
  ['Sales', 'stale', ['source-edited']],
  ['Filtered', 'stale', ['source-edited']],
];
const BOTH_FORMULA = [['source-formula'], ['source-formula']];

describe('the cached result is frozen', () => {
  test('no part of a result can change, and a second read is the same', () => {
    const pkg = open();
    const preview = pivotTablePreview(pkg);
    const source = preview.caches[0]!.definition!.source;
    const attempts: (() => unknown)[] = [
      () => ((source.box as unknown as number[])[3] = 0),
      () => ((preview.tables[0]!.location!.box as unknown as number[])[3] = 0),
      () => (preview.tables as unknown[]).splice(0, 1),
      () => (preview.tables[0]!.problems as unknown[]).push({ code: 'work-limit' }),
      () => (preview.tables[0]!.stale as unknown[]).push('cache-invalid'),
      () => ((preview.tables[0] as { state: string }).state = 'missing'),
      () => (preview.caches as unknown[]).pop(),
      () => (preview.caches[0]!.cacheIds as unknown as number[]).push(9),
      () => (preview.problems as unknown[]).push({ code: 'unlisted-part' }),
      () => (preview.tables[0]!.fields.rows as unknown as number[]).push(2),
    ];
    for (const attempt of attempts) expect(attempt).toThrow();
    const again = pivotTablePreview(pkg);
    expect(again).toBe(preview);
    expect(again.tables.map((t) => t.name)).toEqual(['Sales', 'Filtered']);
    expect(pivotOutputOwner(again, 'Report', 2, 0)).toMatchObject({ name: 'Sales' });
    // The source range is whole, so an edit of `Data!C2`, its last column, is seen.
    expect(afterEdit(pkg)).toEqual(BOTH_EDITED);
  });

  test('a report with a problem that a later step adds is frozen too', () => {
    const preview = pivotTablePreview(
      open(buildPivotWorkbook({ reports: [SALES, { ...SALES, name: 'Twin', output: undefined }] }))
    );
    const problems = preview.tables[1]!.problems;
    expect(problems).toContainEqual({ code: 'overlapping-output' });
    expect(Object.isFrozen(problems) && problems.every((p) => Object.isFrozen(p))).toBe(true);
  });
});

describe('a cache binding that is not certain', () => {
  /** Report `Sales` relates to a second cache over `Report`; the workbook lists cache 1 for it. */
  const mismatched = (attrs = '') =>
    edited((z) => {
      put(
        z,
        CACHE2,
        text(z, CACHE).replace(' r:id="rId1"', attrs).replace('sheet="Data"', 'sheet="Report"')
      );
      addType(z, CACHE2, PIVOT_CONTENT_TYPE.cache);
      replace(z, REPORT_RELS, 'pivotCacheDefinition1.xml', 'pivotCacheDefinition2.xml');
    });

  test('an edit of either candidate source marks the report stale', () => {
    const pkg = open(mismatched());
    expect(pivotTablePreview(pkg).tables[0]!.problems).toEqual([{ code: 'cache-mismatch' }]);
    expect(afterEdit(pkg)).toEqual(BOTH_EDITED);
    expect(afterEdit(open(mismatched()), num('Report', 'H20', 1))[0]).toEqual([
      'Sales',
      'stale',
      ['source-edited'],
    ]);
  });

  test('the invalid flag of either candidate cache marks the report stale', () => {
    const listedInvalid = open(
      edited(
        (z) => replace(z, CACHE, 'recordCount="3"', 'invalid="1" recordCount="3"'),
        mismatched()
      )
    );
    expect(staleOf(listedInvalid)[0]).toEqual(['cache-invalid']);
    expect(staleOf(open(mismatched(' invalid="1"')))[0]).toEqual(['cache-invalid']);
  });

  test('a report whose cache id the workbook does not list is not bound to its cache', () => {
    const pkg = open(buildPivotWorkbook({ workbookCache: 'other-id' }));
    expect(afterEdit(pkg, num('Report', 'H20', 1))).toEqual(BOTH_EDITED);
  });
});

describe('repeated sources and relationship ids', () => {
  test('two source elements leave the source uncertain', () => {
    // `CT_CacheSource` is a choice of at most one element (`sml.xsd`).
    const pkg = open(
      edited((z) =>
        replace(
          z,
          CACHE,
          '<worksheetSource ',
          '<worksheetSource ref="A1:C4" sheet="Report"/><worksheetSource '
        )
      )
    );
    expect(pivotTablePreview(pkg).caches[0]!.definition!.source.availability).toBe('uncertain');
    expect(afterEdit(pkg)).toEqual(BOTH_EDITED);
  });

  test('an external source that also states a sheet range is uncertain, not external', () => {
    const pkg = open(
      edited((z) =>
        replace(
          z,
          CACHE,
          '<cacheSource type="worksheet">',
          '<cacheSource type="external" connectionId="1">'
        )
      )
    );
    expect(pivotTablePreview(pkg).caches[0]!.definition!.source).toMatchObject({
      type: 'external',
      availability: 'uncertain',
    });
    expect(afterEdit(pkg)).toEqual(BOTH_EDITED);
  });

  test('a records id that two relationships have gives ambiguous records', () => {
    const other = '/xl/pivotCache/pivotCacheRecords2.xml';
    const pkg = open(
      edited((z) => {
        put(z, other, text(z, RECORDS).replace('<n v="10"/>', '<n v="55"/>'));
        addRel(z, CACHE_RELS, rel('rId1', PIVOT_REL.records, 'pivotCacheRecords2.xml'));
        addType(z, other, PIVOT_CONTENT_TYPE.records);
      })
    );
    const definition = pivotTablePreview(pkg).caches[0]!.definition!;
    expect(definition.records).toBe('ambiguous');
    expect(definition.recordsPart).toBeUndefined();
    expect(readPivotCacheRecords(pkg, CACHE)).toEqual({ ok: false, reason: 'ambiguous-records' });
  });

  test('a workbook relationship id that two relationships have lists no cache part', () => {
    const pkg = open(
      edited((z) => addRel(z, WORKBOOK_RELS, rel('rIdX1', PIVOT_REL.cache, 'pivotCache/none.xml')))
    );
    const preview = pivotTablePreview(pkg);
    expect(preview.problems).toEqual([{ code: 'unlisted-part', cacheId: 5 }]);
    expect(preview.tables.map((t) => t.problems.map((p) => p.code))).toEqual([
      ['unlisted-cache'],
      ['unlisted-cache'],
    ]);
  });
});

describe('a request for a full calculation', () => {
  /** The worked case (or `base`) with `Data!C2` as a formula, and `edit` applied. */
  const withFormula = (edit: (z: Zip) => void, base?: Uint8Array) =>
    open(
      edited((z) => {
        replace(z, DATA, '<c r="C2"><v>10</v></c>', '<c r="C2"><f>Report!B5</f><v>10</v></c>');
        edit(z);
      }, base)
    );
  const calcPr = (value: string) => (z: Zip) =>
    replace(z, WORKBOOK, 'calcId="191029"', `calcId="191029" fullCalcOnLoad="${value}"`);
  const sheetCalcPr =
    (part: string, value = 'true') =>
    (z: Zip) =>
      replace(z, part, '</sheetData>', `</sheetData><sheetCalcPr fullCalcOnLoad="${value}"/>`);

  test('the workbook flag counts in each form of xsd:boolean, and when damaged', () => {
    for (const value of ['1', 'true', ' true ', 'yes'])
      expect([value, staleOf(withFormula(calcPr(value)))]).toEqual([value, BOTH_FORMULA]);
    for (const value of ['0', ' false '])
      expect([value, staleOf(withFormula(calcPr(value)))]).toEqual([value, [[], []]]);
  });

  test('a flag on any sheet counts: a sheet asks for a calculation of the workbook', () => {
    // 18.3.1.79: the sheet flag is set "when the application should calculate the workbook".
    expect(staleOf(withFormula(sheetCalcPr(DATA)))).toEqual(BOTH_FORMULA);
    expect(staleOf(withFormula(sheetCalcPr(REPORT_SHEET)))).toEqual(BOTH_FORMULA);
    expect(staleOf(withFormula(sheetCalcPr(REPORT_SHEET, ' 1 ')))).toEqual(BOTH_FORMULA);
    expect(staleOf(withFormula(sheetCalcPr(REPORT_SHEET, 'false')))).toEqual([[], []]);
  });

  test('a named source with a sheet flag and a formula is stale; with no formula it is not', () => {
    const named = buildPivotWorkbook({ cache: { source: 'named' } });
    expect(staleOf(withFormula(sheetCalcPr(DATA), named))).toEqual(BOTH_FORMULA);
    expect(staleOf(open(edited(sheetCalcPr(DATA), named)))).toEqual([[], []]);
  });
});

describe('xsd:dateTime values of x:d', () => {
  test('a date that the calendar holds reads; any other value is invalid', () => {
    const valid = [
      '2024-02-29T13:45:00Z',
      '2000-02-29T00:00:00',
      '2025-04-30T24:00:00Z',
      '2025-04-30T24:00:00.000',
      '2025-04-30T12:00:00+14:00',
      '2025-04-30T12:00:00-05:30',
      '10000-01-01T00:00:00',
      ' 2025-01-01T00:00:00.5 ',
    ];
    const invalid = [
      '2025-02-29T12:00:00Z',
      '1900-02-29T00:00:00',
      '2025-02-31T12:00:00Z',
      '2025-04-31T00:00:00',
      '2025-04-30T12:00:00+14:59',
      '2025-04-30T12:00:00+15:00',
      '2025-04-30T24:00:01',
      '2025-04-30T24:00:00.5',
      '2025-04-30T25:00:00',
      '0000-01-01T00:00:00',
      '01000-01-01T00:00:00',
      '2025-13-01T00:00:00',
      '2025-01-01',
    ];
    expect(valid.filter((v) => xsDateTime(v) === undefined)).toEqual([]);
    expect(invalid.filter((v) => xsDateTime(v) !== undefined)).toEqual([]);
    const read = readPivotCacheRecords(
      open(
        buildPivotWorkbook({
          cache: { recordsXml: '<r><d v="2025-02-29T12:00:00Z"/><n v="1"/><n v="2"/></r>' },
        })
      ),
      CACHE
    );
    expect(read.ok && read.records[0]![0]).toEqual({ kind: 'invalid' });
  });
});

describe('a list whose positions are not certain', () => {
  const wrap = (inner: string) =>
    `<mc:AlternateContent xmlns:mc="${MC}"><mc:Fallback>${inner}</mc:Fallback></mc:AlternateContent>`;

  test('a wrapper among the shared items refuses the cache, never shifts an index', () => {
    const pkg = open(
      edited((z) => replace(z, CACHE, '<s v="East"/>', `<s v="X"/>${wrap('<s v="East"/>')}`))
    );
    const preview = pivotTablePreview(pkg);
    expect(preview.caches[0]).toMatchObject({ failure: 'ambiguous-order' });
    expect(preview.tables[0]!.problems).toContainEqual({
      code: 'unreadable-cache',
      detail: 'ambiguous-order',
    });
    expect(readPivotCacheRecords(pkg, CACHE)).toEqual({ ok: false, reason: 'ambiguous-order' });
  });

  test('a wrapper or a repeat in the cache fields or the records refuses the read', () => {
    const fields = open(
      edited((z) =>
        replace(
          z,
          CACHE,
          '<cacheField name="Region"',
          `${wrap('<cacheField name="Extra"/>')}<cacheField name="Region"`
        )
      )
    );
    expect(pivotTablePreview(fields).caches[0]).toMatchObject({ failure: 'ambiguous-order' });
    const twice = open(
      edited((z) => replace(z, CACHE, '</cacheFields>', '</cacheFields><cacheFields count="0"/>'))
    );
    expect(pivotTablePreview(twice).caches[0]).toMatchObject({ failure: 'ambiguous-order' });
    const records = open(
      edited((z) =>
        replace(
          z,
          RECORDS,
          '<r><x v="0"/><x v="0"/>',
          `${wrap('<r><x v="1"/><x v="1"/><n v="1"/></r>')}<r><x v="0"/><x v="0"/>`
        )
      )
    );
    expect(readPivotCacheRecords(records, CACHE)).toEqual({ ok: false, reason: 'ambiguous-order' });
    // The control: a trailing `x:extLst` is part of `CT_PivotCacheRecords`.
    const ext = open(
      edited((z) => replace(z, RECORDS, '</pivotCacheRecords>', '<extLst/></pivotCacheRecords>'))
    );
    const read = readPivotCacheRecords(ext, CACHE);
    expect(read.ok && read.records.length).toBe(3);
  });

  test('a wrapper or a repeat in a field list of a report gives no fields', () => {
    for (const edit of [
      (z: Zip) =>
        replace(
          z,
          REPORT,
          '<pivotField axis="axisRow"',
          `${wrap('<pivotField/>')}<pivotField axis="axisRow"`
        ),
      (z: Zip) => replace(z, REPORT, '<field x="0"/>', `${wrap('<field x="1"/>')}<field x="0"/>`),
      (z: Zip) =>
        replace(
          z,
          REPORT,
          '</rowFields>',
          '</rowFields><rowFields count="1"><field x="1"/></rowFields>'
        ),
    ]) {
      const sales = pivotTablePreview(open(edited(edit))).tables[0]!;
      expect(sales.problems.map((p) => p.code)).toEqual(['ambiguous-order']);
      expect(sales.fields).toEqual({ pivotFields: 0, rows: [], cols: [], pages: [], values: [] });
      // The location still reads, so its cells keep their owner.
      expect(sales.state).toBe('unverified');
    }
  });
});

describe('a content type that changes under a cached part', () => {
  test('a warm part with a new content type is refused, as a cold one is', () => {
    const warm = open();
    pivotTablePreview(warm);
    expect(readPivotCacheRecords(warm, CACHE).ok).toBe(true);
    const retyped = open(
      edited((z) => {
        replace(z, TYPES, PIVOT_CONTENT_TYPE.cache, 'application/xml');
        replace(
          z,
          TYPES,
          override(REPORT, PIVOT_CONTENT_TYPE.table),
          override(REPORT, 'application/xml')
        );
      })
    );
    // The same part objects as the warm package, with the new content types.
    const pkg = { ...warm, parts: new Map(warm.parts).set(TYPES, retyped.parts.get(TYPES)!) };
    for (const p of [pkg, retyped]) {
      const preview = pivotTablePreview(p);
      expect(preview.caches[0]).toMatchObject({ failure: 'wrong-type' });
      expect(preview.tables[0]!.problems).toContainEqual({
        code: 'unreadable-part',
        detail: 'wrong-type',
      });
      expect(readPivotCacheRecords(p, CACHE)).toEqual({ ok: false, reason: 'no-cache' });
    }
  });
});

describe('the shared workbook facts', () => {
  /** `n` reports, each with its own cache over a named source, and `n` extra worksheets. */
  const many = (n: number) =>
    edited(
      (z) => {
        const listing: string[] = [];
        const rels: string[] = [];
        const names: string[] = [];
        for (let i = 1; i <= n; i += 1) {
          listing.push(`<pivotCache cacheId="${i + 4}" r:id="rIdX${i}"/>`);
          if (i > 1) {
            const name = `pivotCache/pivotCacheDefinition${i}.xml`;
            put(z, `/xl/${name}`, text(z, CACHE).replace(' r:id="rId1"', ''));
            rels.push(rel(`rIdX${i}`, PIVOT_REL.cache, name));
            addType(z, `/xl/${name}`, PIVOT_CONTENT_TYPE.cache);
            replace(
              z,
              `/xl/pivotTables/_rels/pivotTable${i}.xml.rels`,
              'pivotCacheDefinition1.xml',
              `pivotCacheDefinition${i}.xml`
            );
          }
          const sheet = `worksheets/sheet${i + 2}.xml`;
          put(z, `/xl/${sheet}`, text(z, DATA));
          rels.push(rel(`rIdS${i}`, WORKSHEET_REL, sheet));
          names.push(`<sheet name="Other${i}" sheetId="${i + 2}" r:id="rIdS${i}"/>`);
          addType(z, `/xl/${sheet}`, WORKSHEET_TYPE);
        }
        addRel(z, WORKBOOK_RELS, rels.join(''));
        replace(z, WORKBOOK, '<pivotCache cacheId="5" r:id="rIdX1"/>', listing.join(''));
        replace(z, WORKBOOK, '</sheets>', `${names.join('')}</sheets>`);
      },
      buildPivotWorkbook({
        cache: { source: 'named' },
        reports: Array.from({ length: n }, (_, i) => ({
          ...SALES,
          name: `T${i}`,
          ref: `A${3 + 6 * i}:D${7 + 6 * i}`,
          cacheId: i + 5,
          output: i === 0 ? SALES.output : undefined,
        })),
      })
    );

  test('each fact visits each sheet once for each preview, however many caches it has', () => {
    const checked = (n: number) => {
      const pkg = open(many(n));
      const store = new WorkbookDocumentStore(pkg);
      store.transact([num('Report', 'H90', 1)]);
      work.reset();
      const preview = pivotTablePreview(store.package, { opened: pkg });
      expect(preview.caches).toHaveLength(n);
      // Each named source is uncertain, so the edit marks every report.
      expect(preview.tables.every((t) => t.stale.includes('source-edited'))).toBe(true);
      return work.snapshot().sheetPartsChecked;
    };
    // `changed` stops at the first changed sheet, `Report`, the second. It runs once, not once
    // for each of the `n` caches, and no other fact is needed after it.
    expect(checked(4)).toBe(2);
    expect(checked(32)).toBe(2);
  });
});

describe('an opened package that the collector cleared', () => {
  test('a cleared opened package matches no call, so a plain preview is unverified', async () => {
    let copy: XlsxPackage | undefined;
    const refs: WeakRef<XlsxPackage>[] = [];
    (() => {
      const opened = open();
      const store = new WorkbookDocumentStore(opened);
      store.transact([num('Data', 'C2', 25)]);
      copy = open(saveXlsx(store.package));
      expect(pivotTablePreview(copy, { opened }).tables.map((t) => t.state)).toEqual([
        'stale',
        'stale',
      ]);
      refs.push(new WeakRef(opened));
    })();
    for (let i = 0; i < 10 && refs[0]!.deref() !== undefined; i += 1) {
      await Bun.sleep(0);
      Bun.gc(true);
    }
    expect(refs[0]!.deref()).toBeUndefined();
    expect(pivotTablePreview(copy!).tables.map((t) => t.state)).toEqual([
      'unverified',
      'unverified',
    ]);
  });
});
