// Regression controls of the table index (change `workbook-table-editing`, task 1.1): strict
// schema reads (namespace, `xsd:unsignedInt`, `xsd:boolean`, `ST_Xstring`), filter references
// and button placement, deduplicated and bounded overlaps, relationship resolution on cold and
// warm reads, and the bounded definition cache with its eviction and disposal.

import { describe, expect, test } from 'bun:test';
import {
  buildXlsx,
  c,
  row,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';
import {
  TABLE_CONTENT_TYPE,
  itemsTableXml,
  tablePreviewWorkbook,
} from '../../../../../scripts/fixtures/table-cases.ts';
import { readXlsx, type XlsxPackage } from '../package/package.ts';
import { sheetTables, workbookTables, type TableProblemCode } from '../workbook/table-index.ts';
import {
  MAX_CACHED_TABLE_CHARGE,
  MAX_CACHED_TABLE_DEFINITIONS,
  readBoolean,
  readUnsigned,
  tableDefinition,
  tableDefinitionCacheTestHooks,
} from '../workbook/table-definition.ts';
import { MAX_SHEET_TABLES } from '../workbook/table-index.ts';
import { tableWorkTestRecorder } from '../workbook/table-work.ts';
import { formulaScope } from '../formula/references.ts';

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const TABLE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/table';
const SHEET = '/xl/worksheets/sheet1.xml';
const enc = new TextEncoder();
const rec = tableWorkTestRecorder();

function open(wb: FixtureWorkbook): XlsxPackage {
  const read = readXlsx(buildXlsx(wb));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

const codes = (st: { problems: readonly { code: TableProblemCode }[] }) =>
  st.problems.map((p) => p.code);

/** The preview workbook with the part of `Items` replaced, and its first table. */
function items(xml: string, extra: Partial<FixtureWorkbook> = {}) {
  const pkg = open({ ...tablePreviewWorkbook({ items: xml }), ...extra });
  const st = sheetTables(pkg, SHEET);
  return { pkg, st, table: st.tables.find((t) => t.partName === '/xl/tables/table1.xml') };
}
const ITEMS = itemsTableXml();

/** `n` one-column tables on column A: two rows each, or all on `A1:A2` when `overlap`. */
function manyTables(n: number, ref: (i: number) => string): FixtureWorkbook {
  const ids = Array.from({ length: n }, (_, i) => i + 1);
  return {
    sheets: [
      {
        name: 'S',
        rows: row(1, [c('A1', 'A')]),
        afterPageSetup: `<tableParts count="${n}">${ids.map((i) => `<tablePart r:id="rIdT${i}"/>`).join('')}</tableParts>`,
        rels: ids.map((i) => [`rIdT${i}`, TABLE_REL, `../tables/table${i}.xml`] as const),
      },
    ],
    extraParts: ids.map(
      (i) =>
        [
          `xl/tables/table${i}.xml`,
          TABLE_CONTENT_TYPE,
          enc.encode(
            `<table xmlns="${NS}" id="${i}" displayName="Table_${i}" ref="${ref(i)}"><tableColumns><tableColumn id="1" name="A"/></tableColumns></table>`
          ),
        ] as const
    ),
  };
}

describe('schema reads', () => {
  test('xsd:unsignedInt: sign, leading zeros and whitespace; anything else is invalid', () => {
    const padded = '1'.padStart(65, '0');
    expect(
      [
        '1',
        '+1',
        '00000000001',
        ' 7\t',
        '4294967295',
        padded,
        '4294967295'.padStart(4096, '0'),
      ].map(readUnsigned)
    ).toEqual([1, 1, 1, 7, 4294967295, 1, 4294967295]);
    // `-0` is refused: the schema validator refuses it for `xs:unsignedInt`.
    expect(
      ['', '+', '-1', '-0', '1.0', 'abc', '4294967296', '42949672950'.padStart(80, '0')].map(
        readUnsigned
      )
    ).toEqual([null, null, null, null, null, null, null, null]);
    expect(readUnsigned(undefined)).toBeUndefined();
    expect([' true', '0', 'maybe'].map(readBoolean)).toEqual([true, false, null]);
  });

  test('a padded count and a signed column id read as numbers', () => {
    const { st, table } = items(
      ITEMS.replace('totalsRowCount="1"', 'totalsRowCount="00000000001"').replace(
        'colId="1"',
        'colId="+1"'
      )
    );
    expect(codes(st)).toEqual([]);
    expect(table?.totalsRowCount).toBe(1);
    expect(table?.filter?.columns.map((f) => f.col)).toEqual([1]);
  });

  test('an invalid number or flag records bad-attribute and takes the schema default', () => {
    const { st, table } = items(
      ITEMS.replace('totalsRowCount="1"', 'totalsRowCount="one"').replace(
        '<filterColumn colId="1">',
        '<filterColumn colId="1" showButton="maybe">'
      )
    );
    expect(codes(st)).toContain('bad-attribute');
    expect(table?.totalsRowCount).toBe(0);
    expect(table?.filter?.columns[0]?.showButton).toBe(true);
  });

  test('a root outside the SpreadsheetML namespace is unreadable, also for the formula scope', () => {
    const xml = ITEMS.replace('<table ', '<custom:table xmlns:custom="urn:custom" ').replace(
      '</table>',
      '</custom:table>'
    );
    const { pkg, st, table } = items(xml);
    expect(table).toBeUndefined();
    expect(codes(st)).toEqual(['unreadable-part']);
    expect(formulaScope(pkg).tables.has('ITEMS')).toBe(false);
  });

  test('a filter criterion outside the namespace, or two criteria, is unknown', () => {
    const foreign = items(
      ITEMS.replace('<customFilters>', '<f:customFilters xmlns:f="urn:custom">').replace(
        '</customFilters>',
        '</f:customFilters>'
      )
    );
    expect(foreign.table?.filter?.columns[0]?.criterion).toBe('unknown');
    expect(codes(foreign.st)).toEqual(['unknown-filter-criterion']);
    const two = items(ITEMS.replace('</customFilters>', '</customFilters><top10 val="1"/>'));
    expect(two.table?.filter?.columns[0]?.criterion).toBe('unknown');
  });

  test('ST_Xstring captions, labels, names and formulas are decoded', () => {
    const { table } = items(
      ITEMS.replace(
        'name="Item" totalsRowLabel="Total"',
        'name="Line_x000D_2" totalsRowLabel="T_x0009_"'
      )
        .replace('displayName="Items"', 'displayName="Items_x005F_x0041_"')
        .replace('SUBTOTAL(109,Items[Qty])', 'SUBTOTAL(109,Items[Qty])&amp;"_x000A_"')
    );
    expect(table?.columns[0]?.name).toBe('Line\r2');
    expect(table?.columns[0]?.totalsRowLabel).toBe('T\t');
    expect(table?.displayName).toBe('Items_x0041_');
    expect(table?.columns[1]?.totalsRowFormula?.text).toBe('SUBTOTAL(109,Items[Qty])&"\n"');
  });

  test('a missing or zero table id, and a missing column id, record bad-id', () => {
    expect(codes(items(ITEMS.replace(' id="1" name="Items"', ' name="Items"')).st)).toEqual([
      'bad-id',
    ]);
    expect(codes(items(ITEMS.replace(' id="1" name="Items"', ' id="0" name="Items"')).st)).toEqual([
      'bad-id',
    ]);
    expect(codes(items(ITEMS.replace('<tableColumn id="1" ', '<tableColumn ')).st)).toEqual([
      'bad-id',
    ]);
  });

  test('a display name that is also a defined name is a workbook problem (18.5.1.2)', () => {
    const { pkg } = items(ITEMS, {
      definedNames: '<definedName name="items">Items!$A$1</definedName>',
    });
    expect(codes(workbookTables(pkg))).toEqual(['table-name-is-defined-name']);
  });
});

describe('identity, content type and cell styles', () => {
  test('a table part with another content type is not read as a table', () => {
    const wb = tablePreviewWorkbook();
    const pkg = open({
      ...wb,
      extraParts: wb.extraParts!.map((p, i) =>
        i === 0 ? ([p[0], 'application/octet-stream', p[2]] as const) : p
      ),
    });
    const st = sheetTables(pkg, SHEET);
    expect(codes(st)).toEqual(['wrong-content-type']);
    expect(st.tables.map((t) => t.displayName)).toEqual(['Rates']);
  });

  test('a display name with a space records bad-display-name (18.5.1.2)', () => {
    expect(codes(items(ITEMS.replace('displayName="Items"', 'displayName="My Items"')).st)).toEqual(
      ['bad-display-name']
    );
  });

  test('an unknown cell style name does not apply; the table name applies to a column without one', () => {
    const { st, table } = items(
      ITEMS.replace('dataCellStyle="Normal"', 'dataCellStyle="NoSuchStyle"').replace(
        'totalsRowCount="1"',
        'totalsRowCount="1" dataCellStyle="Normal"'
      )
    );
    expect(codes(st)).toEqual(['unknown-cell-style']);
    expect(table?.columns[2]?.cellStyle.data).toBe('NoSuchStyle');
    expect(table?.columns[2]?.appliedCellStyle.data).toBeUndefined();
    expect(table?.columns[0]?.appliedCellStyle.data).toBe('Normal');
    expect(table?.appliedCellStyle.data).toBe('Normal');
  });
});

describe('filter references and buttons', () => {
  test('an invalid or absent filter reference is refused, never replaced by the table range', () => {
    for (const xml of [
      ITEMS.replace('ref="A1:D5"', 'ref="???!"'),
      ITEMS.replace(' ref="A1:D5"', ''),
    ]) {
      const { st, table } = items(xml);
      expect(codes(st)).toEqual(['bad-filter-ref']);
      expect(table?.filter?.range).toBeUndefined();
      expect(table?.filter?.buttons).toBeUndefined();
      expect(table?.filter?.columns.map((f) => f.col)).toEqual([undefined]);
    }
  });

  test('a filter narrower than its table puts buttons on its own columns only', () => {
    const { st, table } = items(ITEMS.replace('ref="A1:D5"', 'ref="B1:C5"'));
    expect(codes(st)).toEqual([]);
    expect(table?.filter?.buttons).toEqual({ row: 0, left: 1, right: 2 });
  });

  test('a filter that does not start on the header row, or a table without one, has no buttons', () => {
    const below = items(ITEMS.replace('ref="A1:D5"', 'ref="A2:D5"'));
    expect(codes(below.st)).toEqual(['filter-not-on-header']);
    expect(below.table?.filter?.buttons).toBeUndefined();
    const headless = items(
      ITEMS.replace('totalsRowCount="1"', 'totalsRowCount="1" headerRowCount="0"')
    );
    expect(codes(headless.st)).toContain('filter-not-on-header');
    expect(headless.table?.filter?.buttons).toBeUndefined();
  });

  test('a sheet filter gets buttons only when it meets no table', () => {
    const pkg = open(tablePreviewWorkbook());
    const log = sheetTables(pkg, '/xl/worksheets/sheet2.xml');
    expect(log.filter?.buttons).toEqual({ row: 0, left: 0, right: 1 });
    const wb = tablePreviewWorkbook();
    const clash = open({
      ...wb,
      sheets: [{ ...wb.sheets[0]!, beforeMerges: '<autoFilter ref="B2:B3"/>' }, wb.sheets[1]!],
    });
    const st = sheetTables(clash, SHEET);
    expect(codes(st)).toEqual(['sheet-filter-meets-table']);
    expect(st.filter?.buttons).toBeUndefined();
  });
});

describe('overlaps: one problem for each table, bounded comparisons, no buttons', () => {
  test('16 tables on one range give 16 problems, not 120', () => {
    rec.reset();
    const st = sheetTables(open(manyTables(16, () => 'A1:A2')), SHEET);
    expect(st.problems.length).toBe(16);
    expect(new Set(codes(st))).toEqual(new Set(['overlapping-tables']));
    expect(st.tables.every((t) => t.overlaps)).toBe(true);
    expect(rec.snapshot().overlapChecks).toBe(120);
  });

  test('tables that cannot meet are not compared', () => {
    rec.reset();
    const st = sheetTables(open(manyTables(32, (i) => `A${2 * i - 1}:A${2 * i}`)), SHEET);
    expect(st.problems).toEqual([]);
    expect(rec.snapshot().overlapChecks).toBe(0);
  });

  test(`more than ${MAX_SHEET_TABLES} table parts are refused before any relationship read`, () => {
    rec.reset();
    const st = sheetTables(open(manyTables(MAX_SHEET_TABLES + 1, (i) => `B${i}`)), SHEET);
    expect(codes(st)).toEqual(['too-many-tables']);
    expect(st.tables).toEqual([]);
    expect(rec.snapshot()).toMatchObject({ relationshipReads: 0, definitionReads: 0 });
  });
});

describe('relationship resolution: once on a build, never on a reuse', () => {
  for (const n of [4, 16, 32])
    test(`${n} tables: a cold read resolves ${n} relationships, a warm read none`, () => {
      const pkg = open(manyTables(n, (i) => `A${2 * i - 1}:A${2 * i}`));
      let lookups = 0;
      const has = pkg.parts.has.bind(pkg.parts);
      (pkg.parts as Map<string, unknown>).has = (key: string) => {
        if (key.startsWith('/xl/tables/')) lookups += 1;
        return has(key);
      };
      rec.reset();
      sheetTables(pkg, SHEET);
      // Each relationship is read twice: once resolved, and once as written, to count its id
      // (ECMA-376 Part 2, 6.5.3.4).
      expect(rec.snapshot()).toMatchObject({ relationshipReads: 2 * n, definitionReads: n });
      expect(lookups).toBeLessThanOrEqual(2 * n);
      lookups = 0;
      rec.reset();
      sheetTables(pkg, SHEET);
      expect(rec.snapshot()).toMatchObject({ relationshipReads: 0, partChecks: n, sheetBuilds: 0 });
      expect(lookups).toBe(0);
    });
});

describe('the bounded definition cache', () => {
  const hooks = tableDefinitionCacheTestHooks();
  const part = (i: number, columns = 1, name = 'A') => ({
    kind: 'binary' as const,
    partName: `/xl/tables/t${i}.xml`,
    bytes: enc.encode(
      `<table xmlns="${NS}" id="${i}" displayName="Table_${i}" ref="A1:${columns === 1 ? 'A' : 'XFD'}2"><tableColumns>${Array.from(
        { length: columns },
        (_, k) => `<tableColumn id="${k + 1}" name="${name}${k}"/>`
      ).join('')}</tableColumns></table>`
    ),
  });

  test('the cache keeps at most its entry limit and drops the oldest first', () => {
    hooks.clear();
    const parts = Array.from({ length: MAX_CACHED_TABLE_DEFINITIONS + 4 }, (_, i) => part(i + 1));
    rec.reset();
    for (const p of parts) tableDefinition(p);
    expect(rec.snapshot()).toMatchObject({
      definitionParses: parts.length,
      definitionEvictions: 4,
    });
    expect(hooks.stats().entries).toBe(MAX_CACHED_TABLE_DEFINITIONS);
    rec.reset();
    tableDefinition(parts.at(-1)!);
    expect(rec.snapshot().definitionParses).toBe(0);
    tableDefinition(parts[0]!);
    expect(rec.snapshot().definitionParses).toBe(1);
  });

  test('a definition past the charge limit is read but not kept', () => {
    hooks.clear();
    const big = part(1, 16_384, 'N'.repeat(300));
    rec.reset();
    const definition = tableDefinition(big);
    expect(definition.charge).toBeGreaterThan(MAX_CACHED_TABLE_CHARGE);
    expect(definition.table?.columns.length).toBe(16_384);
    expect(rec.snapshot()).toMatchObject({ definitionParses: 1, definitionsNotKept: 1 });
    expect(hooks.stats()).toEqual({ entries: 0, charge: 0 });
  });

  test('clear releases every entry and its charge; the next read parses again', () => {
    const p = part(9);
    tableDefinition(p);
    expect(hooks.stats().entries).toBeGreaterThan(0);
    hooks.clear();
    expect(hooks.stats()).toEqual({ entries: 0, charge: 0 });
    rec.reset();
    tableDefinition(p);
    expect(rec.snapshot().definitionParses).toBe(1);
  });

  test('a definition goes with its part: a collected part releases its entry', () => {
    hooks.clear();
    (() => {
      for (let i = 0; i < 8; i += 1) tableDefinition(part(100 + i));
    })();
    Bun.gc(true);
    expect(hooks.stats().entries).toBe(0);
  });

  test('the formula scope shares the decode of the table index', () => {
    hooks.clear();
    const pkg = open(tablePreviewWorkbook());
    rec.reset();
    sheetTables(pkg, SHEET);
    formulaScope(pkg);
    expect(rec.snapshot().definitionParses).toBe(2);
  });
});
