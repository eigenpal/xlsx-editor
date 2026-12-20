// The range that a table edit gives a table, and the rows that an append writes over (change
// `workbook-table-editing`, task 2.1; ECMA-376 Part 1, 18.5.1.2, 18.3.1.54, 18.3.1.40, 18.3.1.2,
// 18.10.1.49 and 18.17.5.1).

import { describe, expect, test } from 'bun:test';
import { tablePreviewWorkbook } from '../../../../../scripts/fixtures/table-cases.ts';
import { MAX_ROWS } from '../cell-ref.ts';
import { PIVOT_CONTENT_TYPES, PIVOT_RELS } from '../pivot/pivot-parts.ts';
import { resolveTable } from '../table-edit/resolve.ts';
import type { ResolvedTable } from '../table-edit/table-op-types.ts';
import { emptyRowsRejection, tableRangeRejection } from '../table-edit/validate-range.ts';
import {
  bookWith,
  c,
  measure,
  NS_X,
  open,
  row,
  sheetPartOf,
} from './table-edit-validate-helpers.ts';

const enc = new TextEncoder();
const fixture = open(tablePreviewWorkbook());
const ITEMS = sheetPartOf(fixture, 'Items');
const LOG = sheetPartOf(fixture, 'Log');
const items = resolveTable(fixture, 'Items', 'Items') as ResolvedTable;

describe('tableRangeRejection', () => {
  test('a free range compares with each table of the sheet and reads no cell', () => {
    const { result, work } = measure(() => tableRangeRejection(fixture, ITEMS, [0, 8, 2, 9]));
    expect(result).toBeUndefined();
    expect(work).toEqual({ rangeTablesCompared: 2 });
  });

  test('another table, the sheet filter, and a range outside the grid or of one row', () => {
    const r = tableRangeRejection(fixture, ITEMS, [0, 4, 1, 5])!;
    expect([r.code, r.subject]).toEqual(['table-overlap', 'Rates']);
    const f = tableRangeRejection(fixture, LOG, [0, 0, 1, 1])!;
    expect([f.code, f.subject]).toEqual(['table-overlap', 'Log!A1:B4']);
    expect(tableRangeRejection(fixture, LOG, [5, 0, 7, 1])).toBeUndefined();
    expect(tableRangeRejection(fixture, LOG, [5, 0, 5, 1])?.code).toBe('table-range-invalid');
    expect(tableRangeRejection(fixture, LOG, [5, 0, MAX_ROWS, 1])?.code).toBe(
      'table-range-invalid'
    );
    expect(tableRangeRejection(fixture, LOG, [5, 1, 6, 0])?.code).toBe('table-range-invalid');
    expect(tableRangeRejection(fixture, LOG, [0.5, 0, 6, 0])?.code).toBe('table-range-invalid');
  });

  test('a resize keeps the header row, the left column, and room for its rows', () => {
    expect(tableRangeRejection(fixture, ITEMS, [0, 0, 7, 3], items)).toBeUndefined();
    expect(tableRangeRejection(fixture, ITEMS, [0, 0, 7, 4], items)).toBeUndefined();
    expect(tableRangeRejection(fixture, ITEMS, [0, 0, 7, 5], items)?.subject).toBe('Rates');
    expect(tableRangeRejection(fixture, ITEMS, [1, 0, 7, 3], items)?.code).toBe(
      'table-range-invalid'
    );
    expect(tableRangeRejection(fixture, ITEMS, [0, 1, 7, 3], items)?.code).toBe(
      'table-range-invalid'
    );
    // A header, a totals row and one record: three rows.
    const two = tableRangeRejection(fixture, ITEMS, [0, 0, 1, 3], items)!;
    expect([two.code, two.detail]).toEqual([
      'table-range-invalid',
      'the table needs at least 3 rows',
    ]);
  });

  test('a merged range and an array formula range', () => {
    const rows =
      row(1, [c('A1', 'A')]) +
      row(2, [`<c r="E2"><f t="array" ref="E2:E3">A1:A2</f><v>1</v></c>`]) +
      row(3, [c('E3', 1)]);
    const pkg = open(bookWith(rows, [], { merges: ['C5:D5'] }));
    const S = sheetPartOf(pkg, 'S');
    const m = tableRangeRejection(pkg, S, [3, 0, 5, 3])!;
    expect([m.code, m.subject]).toEqual(['table-overlap', 'S!C5:D5']);
    const a = tableRangeRejection(pkg, S, [0, 3, 1, 4])!;
    expect([a.code, a.subject]).toEqual(['table-overlap', 'S!E2:E3']);
    expect(tableRangeRejection(pkg, S, [0, 0, 1, 1])).toBeUndefined();
    const unread = open(
      bookWith(row(1, [`<c r="A1"><f t="array" ref="A1:B">1</f><v>1</v></c>`]), [])
    );
    expect(tableRangeRejection(unread, sheetPartOf(unread, 'S'), [9, 9, 10, 10])?.detail).toContain(
      'does not read'
    );
  });

  test('the location of a pivot table of the sheet, and a pivot table part that does not read', () => {
    const pivot = (location: string) =>
      `<pivotTableDefinition xmlns="${NS_X}" name="P" cacheId="1" dataCaption="Values">${location}<pivotFields count="0"/></pivotTableDefinition>`;
    const book = (xml: string) =>
      open(
        bookWith(row(1, [c('A1', 'A')]), [], {
          rels: [['rIdP1', PIVOT_RELS.table, '../pivotTables/pivotTable1.xml']],
          extraParts: [
            ['xl/pivotTables/pivotTable1.xml', PIVOT_CONTENT_TYPES.table, enc.encode(xml)],
          ],
        })
      );
    const pkg = book(
      pivot('<location ref="H1:I4" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/>')
    );
    const S = sheetPartOf(pkg, 'S');
    const { result, work } = measure(() => tableRangeRejection(pkg, S, [2, 6, 3, 7]));
    expect([result?.code, result?.subject]).toEqual(['table-overlap', 'S!H1:I4']);
    expect(work).toEqual({ rangePivotsCompared: 1 });
    expect(tableRangeRejection(pkg, S, [5, 6, 6, 7])).toBeUndefined();
    const broken = book('<pivotTableDefinition');
    expect(tableRangeRejection(broken, sheetPartOf(broken, 'S'), [5, 6, 6, 7])?.code).toBe(
      'table-overlap'
    );
  });
});

describe('emptyRowsRejection', () => {
  const rows =
    row(1, [c('A1', 'A'), c('B1', 'B'), c('C1', 'C')]) +
    row(2, [c('A2', 1), c('B2', 2), c('C2', 3)]) +
    row(5, [c('B5', undefined, { s: 1 })]) +
    row(6, [c('A6', undefined, { s: 1 }), c('C6', 7), c('H6', 1)]);
  const pkg = open(
    bookWith(rows, [], {
      styles: { cellXfs: ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'] },
    })
  );
  const S = sheetPartOf(pkg, 'S');

  test('rows without cells and cells with a format only are empty', () => {
    const none = measure(() => emptyRowsRejection(pkg, S, [2, 0, 3, 2]));
    expect(none).toEqual({ result: undefined, work: {} });
    const styled = measure(() => emptyRowsRejection(pkg, S, [2, 0, 4, 2]));
    expect(styled).toEqual({
      result: undefined,
      work: { appendRowsVisited: 1, appendCellsRead: 1 },
    });
  });

  test('a value refuses with its cell; the work is the rows and cells that exist', () => {
    const { result, work } = measure(() => emptyRowsRejection(pkg, S, [2, 0, MAX_ROWS - 1, 2]));
    expect([result?.code, result?.subject]).toEqual(['table-range-invalid', 'S!C6']);
    // Rows 5 and 6; in row 6 the cells A6 and C6, never H6.
    expect(work).toEqual({ appendRowsVisited: 2, appendCellsRead: 3 });
    expect(emptyRowsRejection(pkg, S, [2, 3, MAX_ROWS - 1, 6])).toBeUndefined();
    expect(emptyRowsRejection(pkg, S, [0, 0, MAX_ROWS, 0])?.code).toBe('table-range-invalid');
  });

  test('a formula without a value refuses', () => {
    const f = open(bookWith(row(3, [`<c r="B3"><f>1+1</f></c>`]), []));
    expect(emptyRowsRejection(f, sheetPartOf(f, 'S'), [2, 0, 2, 3])?.subject).toBe('S!B3');
  });
});
