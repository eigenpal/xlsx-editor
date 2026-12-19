// The table and filter index (change `workbook-table-editing`, task 1.1): owners,
// relationships, header rows, stored formulas, filters and the order of the style regions,
// the problems of an inconsistent file, the bounds of hostile input, and the cache. The
// subclauses are in the header of `workbook/table-index.ts`.

import { describe, expect, test } from 'bun:test';
import { strToU8, unzipSync, zipSync } from 'fflate';
import {
  buildXlsx,
  c,
  row,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';
import {
  ITEMS_TOTAL_FORMULA,
  TABLE_CONTENT_TYPE,
  itemsTableXml,
  tablePreviewWorkbook,
} from '../../../../../scripts/fixtures/table-cases.ts';
import { readXlsx, type PackagePart, type XlsxPackage } from '../package/package.ts';
import { sheetByName, workbookIndex } from '../workbook/workbook-index.ts';
import {
  TABLE_STYLE_ORDER,
  sheetTables,
  tableAt,
  tableCellRegions,
  tableCellStyleName,
  workbookTables,
  type SheetTables,
  type TableProblemCode,
} from '../workbook/table-index.ts';
import { tableWorkTestRecorder } from '../workbook/table-work.ts';
import { formulaScope } from '../formula/references.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';

const TABLE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/table';
const enc = new TextEncoder();

function open(wb: FixtureWorkbook): XlsxPackage {
  const read = readXlsx(buildXlsx(wb));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

const partOfSheet = (pkg: XlsxPackage, name: string) =>
  sheetByName(workbookIndex(pkg)!, name)!.partName!;
const tablesOf = (pkg: XlsxPackage, name: string): SheetTables =>
  sheetTables(pkg, partOfSheet(pkg, name));
const codes = (st: { problems: readonly { code: TableProblemCode }[] }) =>
  st.problems.map((p) => p.code);

/** A one-sheet workbook with one table part `xml` at `A1:B3`. */
function oneTable(
  xml: string,
  extra: {
    rels?: readonly (readonly [string, string, string, boolean?])[];
    parts?: string;
  } = {}
): FixtureWorkbook {
  return {
    sheets: [
      {
        name: 'S',
        rows: row(1, [c('A1', 'A'), c('B1', 'B')]) + row(2, [c('A2', 1), c('B2', 2)]),
        afterPageSetup:
          extra.parts ?? '<tableParts count="1"><tablePart r:id="rIdT1"/></tableParts>',
        rels: extra.rels ?? [['rIdT1', TABLE_REL, '../tables/table1.xml']],
      },
    ],
    extraParts: [['xl/tables/table1.xml', TABLE_CONTENT_TYPE, enc.encode(xml)]],
  };
}

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const plain = (
  attrs: string,
  cols = '<tableColumn id="1" name="A"/><tableColumn id="2" name="B"/>'
) => `<table xmlns="${NS}" ${attrs}><tableColumns>${cols}</tableColumns></table>`;

describe('the tables and filters of a sheet', () => {
  const pkg = open(tablePreviewWorkbook());
  const items = tablesOf(pkg, 'Items');

  test('each table part of x:tableParts, through the sheet relationship, in order', () => {
    expect(items.problems).toEqual([]);
    expect(items.tables.map((t) => [t.displayName, t.partName, t.relId, t.id])).toEqual([
      ['Items', '/xl/tables/table1.xml', 'rIdT1', 1],
      ['Rates', '/xl/tables/table2.xml', 'rIdT2', 2],
    ]);
  });

  test('the header, data and totals rows come from @ref and the row counts', () => {
    const t = items.tables[0]!;
    expect(t.range).toEqual([0, 0, 5, 3]);
    expect([t.headerRowCount, t.totalsRowCount, t.totalsRowShown]).toEqual([1, 1, true]);
    expect([t.headerRows, t.dataRows, t.totalsRows]).toEqual([
      [0, 0],
      [1, 4],
      [5, 5],
    ]);
    const rates = items.tables[1]!;
    expect([rates.headerRows, rates.dataRows, rates.totalsRows]).toEqual([
      [0, 0],
      [1, 2],
      undefined,
    ]);
  });

  test('columns: captions, sheet columns, stored formulas as text, totals and formats', () => {
    const [item, qty, price, total] = items.tables[0]!.columns;
    expect([item, qty, price, total].map((col) => [col!.id, col!.name, col!.col])).toEqual([
      [1, 'Item', 0],
      [2, 'Qty', 1],
      [3, 'Price', 2],
      [4, 'Total', 3],
    ]);
    expect(item!.totalsRowFunction).toBe('none');
    expect(item!.totalsRowLabel).toBe('Total');
    expect(qty!.totalsRowFunction).toBe('custom');
    expect(qty!.totalsRowFormula).toEqual({ text: 'SUBTOTAL(109,Items[Qty])', array: false });
    expect(total!.calculatedFormula).toEqual({ text: ITEMS_TOTAL_FORMULA, array: false });
    expect(price!.dxf).toEqual({ data: 1 });
    expect(qty!.extensions).toBe(true);
    expect(items.tables[0]!.extensions).toBe(true);
  });

  test('a table filter is owned by its table; a sheet filter by its sheet', () => {
    const filter = items.tables[0]!.filter!;
    expect(filter.owner).toEqual({ kind: 'table', partName: '/xl/tables/table1.xml' });
    expect(filter.range).toEqual([0, 0, 4, 3]);
    expect(filter.columns).toEqual([
      { colId: 1, col: 1, criterion: 'custom', showButton: true, hiddenButton: false },
    ]);
    expect(filter.extensions).toBe(true);
    expect(items.filter).toBeUndefined();
    expect(items.tables[1]!.filter).toBeUndefined();

    const log = tablesOf(pkg, 'Log');
    expect(log.tables).toEqual([]);
    expect(log.filter?.owner).toEqual({ kind: 'sheet' });
    expect(log.filter?.columns.map((f) => [f.col, f.criterion])).toEqual([[0, 'values']]);
  });

  test('the table style: the workbook style, its band sizes and the regions it shows', () => {
    const style = items.tables[0]!.style!;
    expect(style).toEqual({
      name: 'FixtureStripes',
      showFirstColumn: true,
      showLastColumn: false,
      showRowStripes: true,
      showColumnStripes: false,
      source: 'workbook',
      rowBands: [2, 1],
      columnBands: [1, 1],
    });
    expect(items.tables[1]!.style).toBeUndefined();
  });

  test('style regions apply in the order of 18.8.41, with a row band of 2', () => {
    const t = items.tables[0]!;
    expect(tableCellRegions(t, 0, 0)).toEqual([
      'wholeTable',
      'firstColumn',
      'headerRow',
      'firstHeaderCell',
    ]);
    expect(tableCellRegions(t, 0, 3)).toEqual(['wholeTable', 'headerRow', 'lastHeaderCell']);
    expect(tableCellRegions(t, 1, 1)).toEqual(['wholeTable', 'firstRowStripe']);
    expect(tableCellRegions(t, 2, 1)).toEqual(['wholeTable', 'firstRowStripe']);
    expect(tableCellRegions(t, 3, 1)).toEqual(['wholeTable', 'secondRowStripe']);
    expect(tableCellRegions(t, 4, 1)).toEqual(['wholeTable', 'firstRowStripe']);
    expect(tableCellRegions(t, 1, 0)).toEqual(['wholeTable', 'firstRowStripe', 'firstColumn']);
    expect(tableCellRegions(t, 5, 0)).toEqual([
      'wholeTable',
      'firstColumn',
      'totalRow',
      'firstTotalCell',
    ]);
    expect(tableCellRegions(t, 5, 3)).toEqual(['wholeTable', 'totalRow', 'lastTotalCell']);
    expect(tableCellRegions(t, 6, 0)).toEqual([]);
    // Every list is a subsequence of the order of 18.8.41.
    for (let r = 0; r <= 5; r += 1)
      for (let k = 0; k <= 3; k += 1) {
        const at = tableCellRegions(t, r, k).map((x) => TABLE_STYLE_ORDER.indexOf(x));
        expect(at).toEqual([...at].sort((a, b) => a - b));
      }
  });

  test('a column cell style name has precedence over the table one (18.5.1.3)', () => {
    const t = items.tables[0]!;
    expect(tableCellStyleName(t, t.columns[2]!, 'data')).toBe('Normal');
    expect(tableCellStyleName(t, t.columns[1]!, 'data')).toBeUndefined();
  });

  test('tableAt finds the owner of a cell', () => {
    expect(tableAt(items, 3, 2)?.displayName).toBe('Items');
    expect(tableAt(items, 2, 6)?.displayName).toBe('Rates');
    expect(tableAt(items, 2, 4)).toBeUndefined();
  });

  test('the workbook has no repeated table id or name', () => {
    expect(workbookTables(pkg).problems).toEqual([]);
  });
});

describe('problems of an inconsistent file are recorded, never guessed', () => {
  const cases: readonly (readonly [string, FixtureWorkbook, TableProblemCode])[] = [
    [
      'a missing part',
      oneTable(plain('id="1" displayName="T" ref="A1:B2"'), {
        rels: [['rIdT1', TABLE_REL, '../tables/none.xml']],
      }),
      'missing-part',
    ],
    [
      'a missing relationship',
      oneTable(plain('id="1" displayName="T" ref="A1:B2"'), { rels: [] }),
      'missing-part',
    ],
    [
      'an external relationship',
      oneTable(plain('id="1" displayName="T" ref="A1:B2"'), {
        rels: [['rIdT1', TABLE_REL, 'https://example.com/t.xml', true]],
      }),
      'external-target',
    ],
    [
      'another relationship type',
      oneTable(plain('id="1" displayName="T" ref="A1:B2"'), {
        rels: [['rIdT1', 'http://example.com/other', '../tables/table1.xml']],
      }),
      'not-a-table-relationship',
    ],
    [
      'one part twice',
      oneTable(plain('id="1" displayName="T" ref="A1:B2"'), {
        parts:
          '<tableParts count="2"><tablePart r:id="rIdT1"/><tablePart r:id="rIdT1"/></tableParts>',
      }),
      'duplicate-table-part',
    ],
    [
      'a part with a DTD',
      oneTable(
        `<?xml version="1.0"?><!DOCTYPE t [<!ENTITY a "a">]>${plain('id="1" displayName="T" ref="A1:B2"')}`
      ),
      'unreadable-part',
    ],
    ['another root', oneTable(`<worksheet xmlns="${NS}"/>`), 'unreadable-part'],
    ['no display name', oneTable(plain('id="1" ref="A1:B2"')), 'bad-table'],
    ['a bad reference', oneTable(plain('id="1" displayName="T" ref="A1:B2:C3"')), 'bad-table'],
    [
      'too many header and totals rows',
      oneTable(plain('id="1" displayName="T" ref="A1:B2" headerRowCount="2" totalsRowCount="1"')),
      'bad-row-counts',
    ],
    [
      'fewer columns than @ref',
      oneTable(plain('id="1" displayName="T" ref="A1:C2"')),
      'column-count',
    ],
    [
      'a repeated column id',
      oneTable(
        plain(
          'id="1" displayName="T" ref="A1:B2"',
          '<tableColumn id="1" name="A"/><tableColumn id="1" name="B"/>'
        )
      ),
      'duplicate-column-id',
    ],
    [
      'a repeated column name',
      oneTable(
        plain(
          'id="1" displayName="T" ref="A1:B2"',
          '<tableColumn id="1" name="A"/><tableColumn id="2" name="A"/>'
        )
      ),
      'duplicate-column-name',
    ],
    [
      'a filter outside its table',
      oneTable(
        `<table xmlns="${NS}" id="1" displayName="T" ref="A1:B2"><autoFilter ref="A1:C2"/><tableColumns><tableColumn id="1" name="A"/><tableColumn id="2" name="B"/></tableColumns></table>`
      ),
      'filter-outside-table',
    ],
    [
      'a filter column outside its range',
      oneTable(
        `<table xmlns="${NS}" id="1" displayName="T" ref="A1:B2"><autoFilter ref="A1:B2"><filterColumn colId="7"/></autoFilter><tableColumns><tableColumn id="1" name="A"/><tableColumn id="2" name="B"/></tableColumns></table>`
      ),
      'bad-filter-column',
    ],
    [
      'a differential format outside x:dxfs',
      oneTable(plain('id="1" displayName="T" ref="A1:B2" dataDxfId="9"')),
      'dxf-out-of-range',
    ],
  ];
  test.each(cases)('%s', (_name, wb, code) => {
    const pkg = open(wb);
    expect(codes(tablesOf(pkg, 'S'))).toContain(code);
  });

  test('two tables that overlap, and a sheet filter that meets a table', () => {
    const t1 = plain('id="1" displayName="Table_1" ref="A1:B2"');
    const t2 = plain('id="2" displayName="Table_2" ref="B2:C3"');
    const wb: FixtureWorkbook = {
      sheets: [
        {
          name: 'S',
          rows: row(1, [c('A1', 'A')]),
          beforeMerges: '<autoFilter ref="B1:B4"/>',
          afterPageSetup:
            '<tableParts count="2"><tablePart r:id="rIdT1"/><tablePart r:id="rIdT2"/></tableParts>',
          rels: [
            ['rIdT1', TABLE_REL, '../tables/table1.xml'],
            ['rIdT2', TABLE_REL, '../tables/table2.xml'],
          ],
        },
      ],
      extraParts: [
        ['xl/tables/table1.xml', TABLE_CONTENT_TYPE, enc.encode(t1)],
        ['xl/tables/table2.xml', TABLE_CONTENT_TYPE, enc.encode(t2)],
      ],
    };
    const got = codes(tablesOf(open(wb), 'S'));
    expect(got).toContain('overlapping-tables');
    expect(got).toContain('sheet-filter-meets-table');
  });

  test('a table id or display name that repeats across sheets', () => {
    const xml = plain('id="1" displayName="Same" ref="A1:B2"');
    const sheet = (name: string, n: number) => ({
      name,
      rows: row(1, [c('A1', 'A')]),
      afterPageSetup: '<tableParts count="1"><tablePart r:id="rIdT1"/></tableParts>',
      rels: [['rIdT1', TABLE_REL, `../tables/table${n}.xml`]] as const,
    });
    const pkg = open({
      sheets: [sheet('S1', 1), sheet('S2', 2)],
      extraParts: [
        ['xl/tables/table1.xml', TABLE_CONTENT_TYPE, enc.encode(xml)],
        ['xl/tables/table2.xml', TABLE_CONTENT_TYPE, enc.encode(xml.replace('Same', 'SAME'))],
      ],
    });
    expect(codes(workbookTables(pkg))).toEqual(['duplicate-table-id', 'duplicate-table-name']);
  });

  test('an unreadable table part keeps the workbook open and the part bytes', () => {
    const bad = '<table><unclosed></table>';
    const read = readXlsx(buildXlsx(oneTable(bad)));
    expect(read.ok).toBe(true);
    if (!read.ok) return;
    const part = read.pkg.parts.get('/xl/tables/table1.xml') as PackagePart;
    expect(part.kind).toBe('binary');
    expect(codes(tablesOf(read.pkg, 'S'))).toEqual(['unreadable-part']);
  });
});

describe('file numbers never size work', () => {
  test('a full-grid @ref, huge counts and a huge band size cost the elements that exist', () => {
    const xml =
      `<table xmlns="${NS}" id="1" displayName="T" ref="A1:XFD1048576" headerRowCount="4294967295">` +
      '<tableColumns count="4294967295"><tableColumn id="1" name="A"/></tableColumns>' +
      '<tableStyleInfo name="Big" showRowStripes="1"/></table>';
    const wb = oneTable(xml);
    const pkg = open({
      ...wb,
      styles: {
        tableStyles: [
          '<tableStyle name="Big" count="1"><tableStyleElement type="firstRowStripe" size="4294967295"/></tableStyle>',
        ],
      },
    });
    const rec = tableWorkTestRecorder();
    rec.reset();
    const st = tablesOf(pkg, 'S');
    expect(codes(st)).toEqual(['bad-row-counts', 'column-count']);
    const t = st.tables[0]!;
    expect(t.columns.length).toBe(1);
    expect(t.style?.rowBands).toEqual([1_048_576, 1]);
    expect(tableCellRegions(t, 1_048_575, 16_383)).toEqual([
      'wholeTable',
      'headerRow',
      'lastHeaderCell',
    ]);
    expect(rec.snapshot().definitionReads).toBe(1);
  });

  test('a table named __proto__ is an ordinary name', () => {
    const pkg = open(
      oneTable(plain('id="1" name="__proto__" displayName="__proto__" ref="A1:B2"'))
    );
    expect(tablesOf(pkg, 'S').tables[0]?.displayName).toBe('__proto__');
    expect(({} as Record<string, unknown>).displayName).toBeUndefined();
  });
});

describe('the cache: cold, warm and invalidated reads', () => {
  test('a warm read and a cell edit reuse the index; a changed table part reads that part again', () => {
    const rec = tableWorkTestRecorder();
    const pkg = open(tablePreviewWorkbook());
    rec.reset();
    const cold = tablesOf(pkg, 'Items');
    expect(rec.snapshot()).toMatchObject({
      definitionParses: 2,
      definitionReads: 2,
      sheetBuilds: 1,
    });

    rec.reset();
    expect(tablesOf(pkg, 'Items')).toBe(cold);
    // The formula scope shares the parse of each table part.
    formulaScope(pkg);
    expect(rec.snapshot()).toMatchObject({
      definitionParses: 0,
      definitionReads: 0,
      sheetBuilds: 0,
    });

    const store = new WorkbookDocumentStore(pkg);
    const edit = store.transact([
      {
        op: 'setCellValue',
        sheet: 'Items',
        ref: 'B3',
        value: { type: 'number', value: 6 },
      },
    ]);
    expect(edit.ok).toBe(true);
    rec.reset();
    expect(tablesOf(store.package, 'Items')).toBe(cold);
    expect(rec.snapshot().sheetBuilds).toBe(0);

    // The first shared string adds a content type override: the index builds again, without a
    // parse, because a content type can change what a table part is.
    expect(
      store.transact([
        {
          op: 'setCellValue',
          sheet: 'Items',
          ref: 'A3',
          value: { type: 'string', value: 'Quinces' },
        },
      ]).ok
    ).toBe(true);
    rec.reset();
    expect(tablesOf(store.package, 'Items')).toEqual(cold);
    expect(rec.snapshot()).toMatchObject({ sheetBuilds: 1, definitionParses: 0 });

    // A new table part object, as a later table edit would write it.
    const entries = unzipSync(buildXlsx(tablePreviewWorkbook()));
    entries['xl/tables/table1.xml'] = strToU8(
      itemsTableXml().replace('displayName="Items"', 'displayName="Goods"')
    );
    const changed = readXlsx(zipSync(entries));
    if (!changed.ok) throw new Error('read');
    rec.reset();
    const after = tablesOf(changed.pkg, 'Items');
    expect(after.tables[0]!.displayName).toBe('Goods');
    expect(rec.snapshot()).toMatchObject({ definitionParses: 2, sheetBuilds: 1 });
  });

  test('a format edit that changes the styles part builds the index again without a parse', () => {
    const rec = tableWorkTestRecorder();
    const store = new WorkbookDocumentStore(open(tablePreviewWorkbook()));
    tablesOf(store.package, 'Items');
    const r = store.transact([
      { op: 'applyFormat', sheet: 'Log', ref: 'A1', patch: { bold: true } },
    ]);
    expect(r.ok).toBe(true);
    rec.reset();
    tablesOf(store.package, 'Items');
    expect(rec.snapshot()).toMatchObject({
      definitionParses: 0,
      sheetBuilds: 1,
      definitionReads: 2,
    });
  });
});
