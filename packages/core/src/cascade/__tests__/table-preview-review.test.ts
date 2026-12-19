// Regression controls of the table preview (change `workbook-table-editing`, task 1.2): the cell
// budget over overlapping tables, ambiguous owners, button placement, sheet filter buttons,
// decoded captions, the stale flag after an edit, and the cell index that a header read uses.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import {
  buildXlsx,
  c,
  row,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';
import {
  MISSING_TABLE_STYLE,
  TABLE_CONTENT_TYPE,
  itemsTableXml,
  tablePreviewWorkbook,
} from '../../../../../scripts/fixtures/table-cases.ts';
import { readXlsx, type XlsxPackage } from '../../store/package/package.ts';
import { WorkbookDocumentStore } from '../../store/store/document-store.ts';
import { sheetIndexTestRecorder } from '../../store/workbook/sheet-index.ts';
import { tableWorkTestRecorder } from '../../store/workbook/table-work.ts';
import { MAX_TABLE_PREVIEW_CELLS, tablePreview } from '../table-preview.ts';

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const TABLE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/table';
const enc = new TextEncoder();

function open(wb: FixtureWorkbook): XlsxPackage {
  const read = readXlsx(buildXlsx(wb));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

function preview(pkg: XlsxPackage, sheet: string, view: readonly [number, number, number, number]) {
  const r = tablePreview(pkg, sheet, view);
  if (!r.ok) throw new Error(r.reason);
  return r;
}

/** Two one-column tables on one range. */
function twoOnOne(ref: string): FixtureWorkbook {
  const table = (i: number) =>
    `<table xmlns="${NS}" id="${i}" displayName="Table_${i}" ref="${ref}"><autoFilter ref="${ref}"/><tableColumns><tableColumn id="1" name="A"/></tableColumns></table>`;
  return {
    sheets: [
      {
        name: 'S',
        rows: row(1, [c('A1', 'A')]),
        afterPageSetup:
          '<tableParts count="2"><tablePart r:id="rIdT1"/><tablePart r:id="rIdT2"/></tableParts>',
        rels: [
          ['rIdT1', TABLE_REL, '../tables/table1.xml'],
          ['rIdT2', TABLE_REL, '../tables/table2.xml'],
        ],
      },
    ],
    extraParts: [1, 2].map(
      (i) => [`xl/tables/table${i}.xml`, TABLE_CONTENT_TYPE, enc.encode(table(i))] as const
    ),
  };
}

describe('overlapping tables', () => {
  test('two tables on A1:A32769 are refused before any cell read: 65,538 cells pass the limit', () => {
    const rec = tableWorkTestRecorder();
    const pkg = open(twoOnOne('A1:A32769'));
    rec.reset();
    expect(tablePreview(pkg, 'S', [0, 0, 32_768, 0])).toEqual({
      ok: false,
      reason: 'too-many-cells',
    });
    expect(2 * 32_769).toBeGreaterThan(MAX_TABLE_PREVIEW_CELLS);
    expect(rec.snapshot()).toMatchObject({ cellLookups: 0, headerReads: 0, rowLookups: 0 });
  });

  test('a small overlap shows neither table, and no button', () => {
    const r = preview(open(twoOnOne('A1:A2')), 'S', [0, 0, 9, 9]);
    expect(r.tables.map((t) => [t.table.displayName, t.ambiguous, t.cells.length])).toEqual([
      ['Table_1', true, 0],
      ['Table_2', true, 0],
    ]);
    expect(r.tables.every((t) => t.table.filter?.buttons === undefined)).toBe(true);
  });
});

describe('filter buttons', () => {
  test('a filter narrower than its table shows buttons on its own columns only', () => {
    const wb = tablePreviewWorkbook({
      items: itemsTableXml().replace('ref="A1:D5"', 'ref="B1:C5"'),
    });
    const cells = preview(open(wb), 'Items', [0, 0, 0, 3]).tables[0]!.cells;
    expect(cells.map((x) => x.filterButton)).toEqual([false, true, true, false]);
  });

  test('a filter below the header row shows no button', () => {
    const wb = tablePreviewWorkbook({
      items: itemsTableXml().replace('ref="A1:D5"', 'ref="A2:D5"'),
    });
    const cells = preview(open(wb), 'Items', [0, 0, 0, 3]).tables[0]!.cells;
    expect(cells.map((x) => x.filterButton)).toEqual([false, false, false, false]);
  });

  test('the sheet filter shows its buttons and stored criterion inside the viewport', () => {
    const pkg = open(tablePreviewWorkbook());
    expect(preview(pkg, 'Log', [0, 0, 9, 9]).sheetButtons).toEqual([
      { row: 0, col: 0, criterion: 'values' },
      { row: 0, col: 1 },
    ]);
    expect(preview(pkg, 'Log', [0, 1, 9, 9]).sheetButtons).toEqual([{ row: 0, col: 1 }]);
    expect(preview(pkg, 'Log', [1, 0, 9, 9]).sheetButtons).toEqual([]);
  });
});

describe('stored values', () => {
  test('an escaped caption matches the same escaped header text', () => {
    const encoded = 'Line_x000D_2';
    const wb = tablePreviewWorkbook({
      items: itemsTableXml().replace('name="Item"', `name="${encoded}"`),
    });
    const sheets = [
      { ...wb.sheets[0]!, rows: wb.sheets[0]!.rows.replace('>Item<', `>${encoded}<`) },
      wb.sheets[1]!,
    ];
    const cell = preview(open({ ...wb, sheets }), 'Items', [0, 0, 0, 0]).tables[0]!.cells[0]!;
    expect([cell.caption, cell.captionMatches]).toEqual(['Line\r2', true]);
    expect(cell.value?.value).toEqual({ kind: 'string', text: 'Line\r2' });
  });

  test('a calculated value is marked stale after an edit of its input, and is not recalculated', () => {
    const store = new WorkbookDocumentStore(open(tablePreviewWorkbook()));
    const at = () => preview(store.package, 'Items', [1, 3, 1, 3]).tables[0]!.cells[0]!.value;
    expect(at()).toEqual({ value: { kind: 'number', value: 6 }, formula: true, stale: false });
    expect(
      store.transact([
        { op: 'setCellValue', sheet: 'Items', ref: 'B2', value: { type: 'number', value: 5 } },
      ]).ok
    ).toBe(true);
    expect(at()).toEqual({ value: { kind: 'number', value: 6 }, formula: true, stale: true });
  });

  test('a formula without a stored value shows nothing and is stale', () => {
    const wb = tablePreviewWorkbook();
    const rows = wb.sheets[0]!.rows.replace(
      c('D6', 19.5, { f: 'SUBTOTAL(109,Items[Total])' }),
      c('D6', undefined, { f: 'SUBTOTAL(109,Items[Total])' })
    );
    const cells = preview(
      open({ ...wb, sheets: [{ ...wb.sheets[0]!, rows }, wb.sheets[1]!] }),
      'Items',
      [5, 3, 5, 3]
    ).tables[0]!.cells;
    expect(cells[0]!.value).toEqual({ value: { kind: 'empty' }, formula: true, stale: true });
  });
});

describe('the cell index of a header read', () => {
  test('a viewport without a table cell builds no cell index', () => {
    const sheet = sheetIndexTestRecorder();
    const pkg = open(tablePreviewWorkbook());
    sheet.reset();
    const r = preview(pkg, 'Items', [20, 0, 30, 9]);
    expect(r.tables).toEqual([]);
    expect(sheet.builds).toBe(0);
  });

  test('a filter column is found by a bounded search, with no lookup kept per filter', () => {
    const work = tableWorkTestRecorder();
    const n = 16_384;
    const pkg = open({
      sheets: [
        {
          name: 'Wide',
          rows: row(1, [c('A1', 1)]),
          beforeMerges: `<autoFilter ref="A1:XFD2">${Array.from({ length: n }, (_, i) => `<filterColumn colId="${n - 1 - i}"/>`).join('')}</autoFilter>`,
        },
      ],
    });
    preview(pkg, 'Wide', [0, 9000, 0, 9000]);
    work.reset();
    const r = preview(pkg, 'Wide', [0, 9000, 0, 9003]);
    // Four buttons, each found in at most 15 steps over 16,384 columns in any file order.
    expect(r.sheetButtons.map((b) => b.col)).toEqual([9000, 9001, 9002, 9003]);
    expect(work.snapshot().filterSearchSteps).toBeLessThanOrEqual(4 * 15);
  });

  test('the first preview uses the cell index of the grid; later previews build nothing', () => {
    const sheet = sheetIndexTestRecorder();
    const work = tableWorkTestRecorder();
    for (const n of [10, 100]) {
      const wb = tablePreviewWorkbook();
      const rows = Array.from({ length: n }, (_, i) =>
        row(i + 1, [c(`A${i + 1}`, `item ${i}`)])
      ).join('');
      const pkg = open({ ...wb, sheets: [{ ...wb.sheets[0]!, rows }, wb.sheets[1]!] });
      sheet.reset();
      work.reset();
      preview(pkg, 'Items', [0, 0, 0, 0]);
      // One build of the shared cell index, of the cells that exist.
      expect([sheet.builds, sheet.cells]).toEqual([1, n]);
      expect(work.snapshot()).toMatchObject({ headerReads: 1, rowLookups: 1, cellLookups: 1 });
      sheet.reset();
      work.reset();
      preview(pkg, 'Items', [0, 0, 0, 0]);
      expect([sheet.builds, sheet.cells]).toEqual([0, 0]);
      expect(work.snapshot()).toMatchObject({ sheetBuilds: 0, headerReads: 1, cellLookups: 1 });
    }
  });
});

describe('the catalog fixture table-preview', () => {
  test('the committed file reads cold: totals, buttons, filter, stripes and the missing style control', () => {
    const bytes = new Uint8Array(
      readFileSync(`${import.meta.dir}/../../../../../fixtures/table-preview.xlsx`)
    );
    const read = readXlsx(bytes);
    if (!read.ok) throw new Error('read');
    const r = preview(read.pkg, 'Items', [0, 0, 9, 9]);
    expect(r.problems).toEqual([]);
    const [items, rates] = r.tables;
    expect(items!.table.style).toMatchObject({
      name: 'FixtureStripes',
      source: 'workbook',
      rowBands: [2, 1],
    });
    expect(rates!.table.style).toMatchObject({
      name: MISSING_TABLE_STYLE,
      source: 'implied',
      rowBands: [1, 1],
    });
    const header = items!.cells.filter((x) => x.area === 'header');
    expect(header.map((x) => [x.filterButton, x.criterion ?? null])).toEqual([
      [true, null],
      [true, 'custom'],
      [true, null],
      [true, null],
    ]);
    const totals = items!.cells.filter((x) => x.area === 'totals').map((x) => x.value?.value);
    expect(totals).toEqual([
      { kind: 'string', text: 'Total' },
      { kind: 'number', value: 10 },
      undefined,
      { kind: 'number', value: 19.5 },
    ]);
    expect(items!.cells.find((x) => x.row === 3 && x.col === 1)?.regions).toEqual([
      'wholeTable',
      'secondRowStripe',
    ]);
    expect(rates!.cells.find((x) => x.row === 1 && x.col === 5)?.regions).toEqual([
      'wholeTable',
      'firstRowStripe',
    ]);
    expect(preview(read.pkg, 'Log', [0, 0, 9, 9]).sheetButtons.length).toBe(2);
  });
});
