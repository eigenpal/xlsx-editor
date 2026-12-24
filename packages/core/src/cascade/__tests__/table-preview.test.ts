// The table preview (change `workbook-table-editing`, task 1.2, work check `table.preview`):
// stored headers, filters, totals and calculated columns for the visible cells; unknown
// extensions through open, edit, save and reopen; no evaluation on open; the structural
// refusal of a sheet with a table; and the work of cold, warm and invalidated reads against
// an uncached answer, with a negative control that scans every record for a header through the
// fault hook of the preview and its real counters.

import { describe, expect, test } from 'bun:test';
import { strFromU8, unzipSync } from 'fflate';
import { buildXlsx, c, NS_R, NS_X, row } from '../../../../../scripts/fixtures/builder.ts';
import { columnLetters } from '../../store/cell-ref.ts';
import {
  FIXTURE_EXT_NS,
  FIXTURE_EXT_URI,
  ITEMS_TOTAL_FORMULA,
  TABLE_CONTENT_TYPE,
  tablePreviewWorkbook,
} from '../../../../../scripts/fixtures/table-cases.ts';
import { readXlsx, xmlPartOf, type XlsxPackage } from '../../store/package/package.ts';
import { saveXlsx } from '../../store/package-write/save.ts';
import { WorkbookDocumentStore } from '../../store/store/document-store.ts';
import { sheetIndex } from '../../store/workbook/sheet-index.ts';
import { sheetByName, workbookIndex } from '../../store/workbook/workbook-index.ts';
import { attr, child, children, textOf } from '../../store/package/query.ts';
import { sheetTables, type TableInfo, type TableRange } from '../../store/workbook/table-index.ts';
import { tableWorkTestRecorder } from '../../store/workbook/table-work.ts';
import {
  MAX_TABLE_PREVIEW_CELLS,
  tablePreview,
  tablePreviewTestFaults,
  type TablePreviewCell,
} from '../table-preview.ts';

function open(bytes: Uint8Array): XlsxPackage {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

const fixtureBytes = () => buildXlsx(tablePreviewWorkbook());
const VIEW: TableRange = [0, 0, 29, 9];

function preview(pkg: XlsxPackage, sheet = 'Items', view = VIEW) {
  const r = tablePreview(pkg, sheet, view);
  if (!r.ok) throw new Error(r.reason);
  return r;
}

const at = (cells: readonly TablePreviewCell[], row: number, col: number) =>
  cells.find((x) => x.row === row && x.col === col)!;
const shown = (cell: TablePreviewCell) => cell.value?.value;

describe('the preview shows what the file stores', () => {
  const pkg = open(fixtureBytes());
  const r = preview(pkg);
  const items = r.tables.find((t) => t.table.displayName === 'Items')!;

  test('header cells: caption, stored text, filter button and stored criterion', () => {
    expect(
      items.cells
        .filter((x) => x.area === 'header')
        .map((x) => [x.caption, shown(x), x.captionMatches, x.filterButton, x.criterion ?? null])
    ).toEqual([
      ['Item', { kind: 'string', text: 'Item' }, true, true, null],
      ['Qty', { kind: 'string', text: 'Qty' }, true, true, 'custom'],
      ['Price', { kind: 'string', text: 'Price' }, true, true, null],
      ['Total', { kind: 'string', text: 'Total' }, true, true, null],
    ]);
  });

  test('a calculated column shows each stored value and keeps the formula as text', () => {
    const d = [1, 2, 3, 4].map((row) => at(items.cells, row, 3));
    expect(d.map((x) => shown(x))).toEqual(
      [6, 7.5, 4, 6].map((value) => ({ kind: 'number', value }))
    );
    expect(d.every((x) => x.calculatedFormula?.text === ITEMS_TOTAL_FORMULA)).toBe(true);
    expect(d.every((x) => x.value?.formula === true && x.value.stale === false)).toBe(true);
  });

  test('the totals row shows stored totals, the label and the stored formulas', () => {
    const [a, b, cc, d] = [0, 1, 2, 3].map((col) => at(items.cells, 5, col));
    expect(a!.totals).toEqual({ function: 'none', label: 'Total' });
    expect(shown(a!)).toEqual({ kind: 'string', text: 'Total' });
    expect(b!.totals?.formula?.text).toBe('SUBTOTAL(109,Items[Qty])');
    expect(shown(b!)).toEqual({ kind: 'number', value: 10 });
    expect(cc!.value).toBeUndefined();
    expect(shown(d!)).toEqual({ kind: 'number', value: 19.5 });
  });

  test('style regions and cell style names come from the index', () => {
    expect(at(items.cells, 3, 1).regions).toEqual(['wholeTable', 'secondRowStripe']);
    expect(at(items.cells, 2, 2).cellStyle).toBe('Normal');
  });

  test('a table without a filter shows no filter button; a sheet filter is owned by the sheet', () => {
    const rates = r.tables.find((t) => t.table.displayName === 'Rates')!;
    expect(rates.cells.filter((x) => x.area === 'header').map((x) => x.filterButton)).toEqual([
      false,
      false,
    ]);
    const log = preview(pkg, 'Log');
    expect(log.tables).toEqual([]);
    expect(log.sheetFilter?.owner).toEqual({ kind: 'sheet' });
  });

  test('a viewport reads only the visible cells of each table', () => {
    const part = preview(pkg, 'Items', [2, 1, 3, 2]);
    expect(part.tables.map((t) => t.cells.map((x) => [x.row, x.col]))).toEqual(
      [
        [
          [2, 1],
          [2, 2],
          [3, 1],
          [3, 2],
        ],
        [],
      ].filter((cells) => cells.length)
    );
  });

  test('a large or invalid viewport is refused, never cut short', () => {
    expect(tablePreview(pkg, 'Items', [0, 0, 1_048_575, 16_383])).toEqual({
      ok: false,
      reason: 'viewport-too-large',
    });
    expect(tablePreview(pkg, 'Items', [0, 0, MAX_TABLE_PREVIEW_CELLS, 0])).toEqual({
      ok: false,
      reason: 'viewport-too-large',
    });
    expect(tablePreview(pkg, 'Items', [3, 0, 1, 0])).toEqual({ ok: false, reason: 'bad-viewport' });
    expect(tablePreview(pkg, 'Items', [0.5, 0, 1, 0])).toEqual({
      ok: false,
      reason: 'bad-viewport',
    });
    expect(tablePreview(pkg, 'Missing', VIEW)).toEqual({ ok: false, reason: 'no-sheet' });
  });

  test('a header cell that differs from its caption shows the stored text and the mismatch', () => {
    const wb = tablePreviewWorkbook();
    const sheets = [
      { ...wb.sheets[0]!, rows: wb.sheets[0]!.rows.replace(c('B1', 'Qty'), c('B1', 'Amount')) },
      wb.sheets[1]!,
    ];
    const cell = at(preview(open(buildXlsx({ ...wb, sheets }))).tables[0]!.cells, 0, 1);
    expect([cell.caption, shown(cell), cell.captionMatches]).toEqual([
      'Qty',
      { kind: 'string', text: 'Amount' },
      false,
    ]);
  });
});

describe('no evaluation on open', () => {
  test('stored totals and calculated values that are not their true results show as stored', () => {
    const wb = tablePreviewWorkbook();
    const rows = wb.sheets[0]!.rows.replace(
      c('B6', 10, { f: 'SUBTOTAL(109,Items[Qty])' }),
      c('B6', 999, { f: 'SUBTOTAL(109,Items[Qty])' })
    ).replace(c('D2', 6, { f: ITEMS_TOTAL_FORMULA }), c('D2', 123, { f: ITEMS_TOTAL_FORMULA }));
    const bytes = buildXlsx({ ...wb, sheets: [{ ...wb.sheets[0]!, rows }, wb.sheets[1]!] });
    const pkg = open(bytes);
    const cells = preview(pkg).tables[0]!.cells;
    expect(shown(at(cells, 5, 1))).toEqual({ kind: 'number', value: 999 });
    expect(shown(at(cells, 1, 3))).toEqual({ kind: 'number', value: 123 });
    // Open, preview and save without an edit write no calculation flag and change no value.
    const saved = unzipSync(saveXlsx(pkg));
    expect(strFromU8(saved['xl/workbook.xml']!)).not.toContain('fullCalcOnLoad');
    expect(strFromU8(saved['xl/worksheets/sheet1.xml']!)).toContain('<v>999</v>');
  });
});

describe('unknown extensions and the table parts survive open, edit, save and reopen', () => {
  test('a cell edit keeps every table part byte for byte, with its extensions', () => {
    const bytes = fixtureBytes();
    const original = unzipSync(bytes);
    const store = new WorkbookDocumentStore(open(bytes));
    const r = store.transact([
      {
        op: 'setCellValue',
        sheet: 'Items',
        ref: 'A3',
        value: { type: 'string', value: 'Quinces' },
      },
    ]);
    expect(r.ok).toBe(true);
    const savedBytes = saveXlsx(store.package);
    const saved = unzipSync(savedBytes);
    for (const name of ['xl/tables/table1.xml', 'xl/tables/table2.xml'])
      expect(saved[name]).toEqual(original[name]!);
    const table = strFromU8(saved['xl/tables/table1.xml']!);
    for (const kept of ['table', 'column', 'filter'])
      expect(table).toContain(
        `<ext uri="${FIXTURE_EXT_URI}" xmlns:fx="${FIXTURE_EXT_NS}"><fx:kept value="${kept}"/></ext>`
      );
    const sheet = strFromU8(saved['xl/worksheets/sheet1.xml']!);
    expect(sheet).toContain('<tablePart r:id="rIdT1"/>');
    expect(strFromU8(saved['xl/worksheets/_rels/sheet1.xml.rels']!)).toContain(
      '../tables/table1.xml'
    );
    expect(strFromU8(saved['[Content_Types].xml']!)).toContain('/xl/tables/table1.xml');

    const reopened = open(savedBytes);
    const before = sheetTables(open(bytes), '/xl/worksheets/sheet1.xml');
    const after = sheetTables(reopened, '/xl/worksheets/sheet1.xml');
    expect(after).toEqual(before);
    expect(shown(at(preview(reopened).tables[0]!.cells, 2, 0))).toEqual({
      kind: 'string',
      text: 'Quinces',
    });
    // The hidden rows and the sheet filter stay as the file wrote them.
    const log = xmlPartOf(reopened, sheetByName(workbookIndex(reopened)!, 'Log')!.partName)!;
    expect(attr(child(log.root, 'x:autoFilter'), 'ref')).toBe('A1:B4');
    expect(attr(sheetIndex(log).rows.get(3), 'hidden')).toBe('1');
  });

  test('a structural edit of a sheet with a table is still refused, and writes nothing', () => {
    const store = new WorkbookDocumentStore(open(fixtureBytes()));
    const before = store.package;
    const r = store.transact([{ op: 'insertRows', sheet: 'Items', start: 2, count: 1 }]);
    expect(r.ok ? null : r.rejection.code).toBe('structure-blocked');
    expect(store.package).toBe(before);
  });

  test('a filter on a separate worksheet permits deletion of a visible record only', () => {
    const bytes = fixtureBytes();
    const store = new WorkbookDocumentStore(open(bytes));
    const before = store.package;
    const hidden = store.transact([{ op: 'deleteRows', sheet: 'Log', start: 4, count: 1 }]);
    expect(hidden.ok ? null : hidden.rejection.code).toBe('filter-hidden-record');
    expect(store.package).toBe(before);

    const visible = store.transact([{ op: 'deleteRows', sheet: 'Log', start: 2, count: 1 }]);
    expect(visible.ok).toBe(true);
    const saved = saveXlsx(store.package);
    const pkg = open(saved);
    const log = xmlPartOf(pkg, sheetByName(workbookIndex(pkg)!, 'Log')!.partName)!;
    const rows = sheetIndex(log).rows;
    expect(attr(child(log.root, 'x:autoFilter'), 'ref')).toBe('A1:B3');
    expect(children(rows.get(1), 'x:c').map(textOf)).toEqual(['Tue', '6']);
    expect(children(rows.get(2), 'x:c').map(textOf)).toEqual(['Wed', '2']);
    expect(attr(rows.get(2), 'hidden')).toBe('1');
    expect(rows.get(3)).toBeUndefined();
    const original = unzipSync(bytes);
    const updated = unzipSync(saved);
    expect(strFromU8(updated['xl/workbook.xml']!)).toContain('Log!$A$1:$B$3');
    for (const part of ['xl/tables/table1.xml', 'xl/tables/table2.xml'])
      expect(updated[part]).toEqual(original[part]!);
  });
});

// ---------------------------------------------------------------- work check `table.preview`

/** The visible table cells of a viewport, from the index alone: the expected work. */
function visibleCells(tables: readonly TableInfo[], view: TableRange) {
  let cells = 0;
  let headers = 0;
  let rows = 0;
  for (const t of tables) {
    const top = Math.max(t.range[0], view[0]);
    const bottom = Math.min(t.range[2], view[2]);
    const left = Math.max(t.range[1], view[1]);
    const right = Math.min(t.range[3], view[3]);
    if (top > bottom || left > right) continue;
    rows += bottom - top + 1;
    cells += (bottom - top + 1) * (right - left + 1);
    if (t.headerRows && t.headerRows[0] >= top && t.headerRows[0] <= bottom)
      headers += right - left + 1;
  }
  return { cells, headers, rows };
}

/**
 * The bound of the work check: header reads equal the visible header cells, each visible row of
 * a table is looked up once, and no cell lookup falls outside the visible table cells.
 */
function withinBounds(
  counts: Readonly<Record<string, number>>,
  expected: { cells: number; headers: number; rows: number }
): boolean {
  return (
    counts.headerReads === expected.headers &&
    counts.rowLookups === expected.rows &&
    counts.cellLookups <= expected.cells
  );
}

describe('work check table.preview: cold, warm and invalidated reads', () => {
  test('cold, warm and invalidated previews equal an uncached answer and stay in bounds', () => {
    const rec = tableWorkTestRecorder();
    // The uncached answer: a fresh read of the same bytes.
    const uncached = preview(open(fixtureBytes()));
    const pkg = open(fixtureBytes());

    rec.reset();
    const cold = preview(pkg);
    const coldCounts = rec.snapshot();
    expect(cold).toEqual(uncached);
    expect(coldCounts).toMatchObject({ definitionParses: 2, sheetBuilds: 1, filterColumns: 1 });
    const expected = visibleCells(sheetTables(pkg, '/xl/worksheets/sheet1.xml').tables, VIEW);
    expect(expected).toEqual({ cells: 30, headers: 6, rows: 9 });
    expect(withinBounds(coldCounts, expected)).toBe(true);

    rec.reset();
    expect(preview(pkg)).toEqual(cold);
    const warm = rec.snapshot();
    expect(warm).toMatchObject({
      definitionParses: 0,
      definitionReads: 0,
      sheetBuilds: 0,
      filterColumns: 0,
    });
    expect(withinBounds(warm, expected)).toBe(true);

    const store = new WorkbookDocumentStore(pkg);
    const value = { type: 'string', value: 'Count' } as const;
    // A stored caption mismatch is readable. A cell edit cannot introduce one.
    const rejected = store.transact([{ op: 'setCellValue', sheet: 'Items', ref: 'B1', value }]);
    expect(rejected.ok).toBe(false);
    expect(store.package).toBe(pkg);
    expect(preview(store.package)).toEqual(cold);

    // A record edit invalidates the preview without a column rename.
    expect(store.transact([{ op: 'setCellValue', sheet: 'Items', ref: 'B2', value }]).ok).toBe(
      true
    );
    rec.reset();
    const invalidated = preview(store.package);
    const inv = rec.snapshot();
    // The first shared string adds a content type override, so the index builds once again
    // from the kept definitions, with no parse.
    expect(inv).toMatchObject({ definitionParses: 0, sheetBuilds: 1 });
    expect(withinBounds(inv, expected)).toBe(true);
    const header = at(invalidated.tables[0]!.cells, 0, 1);
    expect([shown(header), header.captionMatches]).toEqual([{ kind: 'string', text: 'Qty' }, true]);
    expect(shown(at(invalidated.tables[0]!.cells, 1, 1))).toEqual({
      kind: 'string',
      text: 'Count',
    });
    expect(invalidated).toEqual(preview(open(saveXlsx(store.package))));
  });

  test('a cold open counts each table definition and stored filter once', () => {
    const rec = tableWorkTestRecorder();
    rec.reset();
    const pkg = open(fixtureBytes());
    preview(pkg);
    preview(pkg, 'Log');
    expect(rec.snapshot()).toMatchObject({
      definitionParses: 2,
      definitionReads: 2,
      sheetBuilds: 2,
      filterColumns: 2,
    });
  });

  test('preview work stays the same when unrelated tables, columns, relationships and rows grow', () => {
    const rec = tableWorkTestRecorder();
    /** Items plus `extra` one-column tables far below, a wide table to the right, and hyperlinks. */
    const variant = (extra: number, width: number, links: number, rows: number) => {
      const wb = tablePreviewWorkbook();
      const sheet = wb.sheets[0]!;
      const ids = Array.from({ length: extra }, (_, i) => i + 3);
      const wideRef = `I1:${columnLetters(8 + width)}2`;
      const wide = `<table xmlns="${NS_X}" id="99" displayName="Wide" ref="${wideRef}"><tableColumns>${Array.from(
        { length: width },
        (_, k) => `<tableColumn id="${k + 1}" name="W${k}"/>`
      ).join('')}</tableColumns></table>`;
      const far = (i: number) =>
        `<table xmlns="${NS_X}" id="${i}" displayName="Far${i}" ref="A${1000 + 2 * i}:A${1001 + 2 * i}"><tableColumns><tableColumn id="1" name="A"/></tableColumns></table>`;
      const filler = Array.from({ length: rows }, (_, i) =>
        row(100 + i, [c(`A${100 + i}`, i)])
      ).join('');
      return open(
        buildXlsx({
          ...wb,
          sheets: [
            {
              ...sheet,
              rows: sheet.rows + filler,
              afterPageSetup: `<tableParts count="${3 + extra}"><tablePart r:id="rIdT1"/><tablePart r:id="rIdT2"/><tablePart r:id="rIdW"/>${ids.map((i) => `<tablePart r:id="rIdF${i}"/>`).join('')}</tableParts>`,
              rels: [
                ...sheet.rels!,
                ['rIdW', `${NS_R}/table`, '../tables/wide.xml'],
                ...ids.map((i) => [`rIdF${i}`, `${NS_R}/table`, `../tables/far${i}.xml`] as const),
                ...Array.from(
                  { length: links },
                  (_, i) =>
                    [`rIdL${i}`, `${NS_R}/hyperlink`, `https://example.com/${i}`, true] as const
                ),
              ],
            },
            wb.sheets[1]!,
          ],
          extraParts: [
            ...wb.extraParts!,
            ['xl/tables/wide.xml', TABLE_CONTENT_TYPE, new TextEncoder().encode(wide)],
            ...ids.map(
              (i) =>
                [
                  `xl/tables/far${i}.xml`,
                  TABLE_CONTENT_TYPE,
                  new TextEncoder().encode(far(i)),
                ] as const
            ),
          ],
        })
      );
    };
    const warmWork = (pkg: XlsxPackage) => {
      preview(pkg, 'Items', [0, 0, 1, 3]);
      rec.reset();
      preview(pkg, 'Items', [0, 0, 1, 3]);
      // A reuse compares each table part once, and the preview clips each table once.
      const { tableVisits, partChecks, ...rest } = rec.snapshot();
      return { tableVisits, partChecks, rest };
    };
    const base = warmWork(variant(0, 1, 0, 0));
    expect(base.rest).toMatchObject({
      headerReads: 4,
      rowLookups: 2,
      cellLookups: 8,
      sheetBuilds: 0,
    });
    for (const [extra, width, links, rows] of [
      [16, 1, 0, 0],
      [0, 200, 0, 0],
      [0, 1, 64, 0],
      [0, 1, 0, 500],
    ] as const) {
      const got = warmWork(variant(extra, width, links, rows));
      expect(got.rest).toEqual(base.rest);
      expect([got.tableVisits, got.partChecks]).toEqual([3 + extra, 3 + extra]);
    }
  });

  test('negative control: a header lookup that scans every record fails the bound', () => {
    const rec = tableWorkTestRecorder();
    const pkg = open(fixtureBytes());
    const expected = visibleCells(sheetTables(pkg, '/xl/worksheets/sheet1.xml').tables, VIEW);
    const good = preview(pkg);
    tablePreviewTestFaults({ scanHeaders: true });
    try {
      rec.reset();
      const scanned = preview(pkg);
      const counts = rec.snapshot();
      // The same answer, through the real counters, with more work than the bound allows.
      expect(scanned).toEqual(good);
      expect(withinBounds(counts, expected)).toBe(false);
      expect(counts.cellLookups).toBeGreaterThan(expected.cells);
    } finally {
      tablePreviewTestFaults({ scanHeaders: false });
    }
    rec.reset();
    preview(pkg);
    expect(withinBounds(rec.snapshot(), expected)).toBe(true);
  });
});
