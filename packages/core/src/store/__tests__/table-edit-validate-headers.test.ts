// The column names of a new table, and the guard on header cell edits (change
// `workbook-table-editing`, task 2.1; ECMA-376 Part 1, 18.5.1.3, 18.4.8, 18.3.1.53 and 18.3.1.96).

import { describe, expect, test } from 'bun:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { buildXlsx } from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx } from '../package/package.ts';
import { tablePreviewWorkbook } from '../../../../../scripts/fixtures/table-cases.ts';
import { MAX_COLS } from '../cell-ref.ts';
import { applyOps, type OpRejection } from '../store/ops.ts';
import type { XlsxPackage } from '../package/package.ts';
import { headerEditRejection, headerNames } from '../table-edit/validate-headers.ts';
import { bookWith, c, measure, open, row, sheetPartOf } from './table-edit-validate-helpers.ts';

const names = (r: readonly string[] | OpRejection) =>
  'code' in r ? [r.code, r.subject, r.detail] : r;

describe('headerNames', () => {
  const fixture = open(tablePreviewWorkbook());
  const ITEMS = sheetPartOf(fixture, 'Items');

  test('the text of each header cell, one read for each', () => {
    const { result, work } = measure(() => headerNames(fixture, ITEMS, [0, 0, 5, 3]));
    expect(result).toEqual(['Item', 'Qty', 'Price', 'Total']);
    expect(work).toEqual({ headerCellsRead: 4 });
  });

  test('shared, rich, inline, boolean and plain number text', () => {
    const pkg = open(
      bookWith(
        row(1, [
          c('A1', 0, { t: 's' }),
          c('B1', 1, { t: 's' }),
          c('C1', 'Inline'),
          c('D1', true),
          c('E1', 2024),
          c('F1', -1.25),
        ]),
        [],
        {
          strings: ['Plain'],
          rawStrings: [
            '<si><r><t>Ri</t></r><r><rPr><b/></rPr><t>ch</t></r><rPh sb="0" eb="1"><t>x</t></rPh></si>',
          ],
        }
      )
    );
    expect(headerNames(pkg, sheetPartOf(pkg, 'S'), [0, 0, 1, 5])).toEqual([
      'Plain',
      'Rich',
      'Inline',
      'TRUE',
      '2024',
      '-1.25',
    ]);
  });

  test('a blank, a repeat without case, a formula, an error and other forms refuse', () => {
    const pkg = open(
      bookWith(
        row(1, [
          c('A1', 'Key'),
          c('C1', 'Key'),
          c('D1', 'key'),
          c('E1', 2, { f: '1+1' }),
          c('F1', '#N/A', { t: 'e' }),
          c('G1', 45000, { s: 1 }),
          c('H1', '1E+30', { t: 'n' }),
          c('I1', ' '),
          c('J1', 'x'.repeat(256)),
        ]),
        [],
        {
          styles: {
            cellXfs: [
              '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
            ],
          },
        }
      )
    );
    const S = sheetPartOf(pkg, 'S');
    const at = (col: number) => names(headerNames(pkg, S, [0, col, 1, col]));
    expect(names(headerNames(pkg, S, [0, 0, 1, 1]))).toEqual([
      'table-headers-invalid',
      'S!B1',
      'the header cell is blank',
    ]);
    expect(names(headerNames(pkg, S, [0, 2, 1, 3]))).toEqual([
      'table-headers-invalid',
      'S!D1',
      'the header repeats C1 without case',
    ]);
    expect(at(4)[2]).toBe('the header cell holds a formula');
    expect(at(5)[2]).toBe('the header cell holds an error');
    expect(at(6)[2]).toBe('the header cell holds no text that a column name can take');
    expect(at(7)[2]).toBe('the header cell holds no text that a column name can take');
    expect(at(8)[2]).toBe('the header cell is blank');
    expect(at(9)[2]).toBe('a column name has at most 255 characters');
  });

  test('a header row as wide as the grid stops at its first missing cell', () => {
    const pkg = open(bookWith(row(1, [c('A1', 'A'), c('B1', 'B')]), []));
    const { result, work } = measure(() =>
      headerNames(pkg, sheetPartOf(pkg, 'S'), [0, 0, 1, MAX_COLS - 1])
    );
    expect(names(result)).toEqual(['table-headers-invalid', 'S!C1', 'the header cell is blank']);
    expect(work).toEqual({ headerCellsRead: 3 });
    expect(names(headerNames(pkg, sheetPartOf(pkg, 'S'), [0, 0, 1, MAX_COLS]))[0]).toBe(
      'table-range-invalid'
    );
  });
});

describe('a number header and its cell format (18.3.1.4, 18.8.10, 18.8.45)', () => {
  // `x:c/@s` defaults to 0 (`CT_Cell`), so a cell with `s="0"` or no `@s` takes the first
  // `x:xf` of `x:cellXfs`. A number shows as its stored text only with number format 0.
  function header(style: string, first: number, styles = true): XlsxPackage {
    const files = unzipSync(
      buildXlsx(bookWith(row(1, [`<c r="A1"${style}><v>45000</v></c>`]), [], {}))
    );
    const xml = strFromU8(files['xl/styles.xml']!);
    const next = xml.replace(
      /(<cellXfs count="\d+"><xf) numFmtId="0"/,
      `$1 numFmtId="${first}" applyNumberFormat="1"`
    );
    expect(next).not.toBe(xml);
    files['xl/styles.xml'] = strToU8(next);
    if (!styles) {
      delete files['xl/styles.xml'];
      const rels = strFromU8(files['xl/_rels/workbook.xml.rels']!);
      files['xl/_rels/workbook.xml.rels'] = strToU8(
        rels.replace(/<Relationship [^>]*styles\.xml"\/>/, '')
      );
      const types = strFromU8(files['[Content_Types].xml']!);
      files['[Content_Types].xml'] = strToU8(
        types.replace(/<Override PartName="\/xl\/styles\.xml"[^>]*\/>/, '')
      );
    }
    const read = readXlsx(zipSync(files));
    if (!read.ok) throw new Error(JSON.stringify(read.error));
    return read.pkg;
  }
  const caption = (pkg: XlsxPackage) =>
    names(headerNames(pkg, sheetPartOf(pkg, 'S'), [0, 0, 1, 0]));

  for (const style of ['', ' s="0"'])
    test(`a date format in the first cell format refuses: ${style || 'no @s'}`, () => {
      expect(caption(header(style, 14))[0]).toBe('table-headers-invalid');
      expect(caption(header(style, 9))[0]).toBe('table-headers-invalid');
      // Control: General in the first cell format gives the stored text.
      expect(caption(header(style, 0))).toEqual(['45000']);
    });

  test('a workbook with no styles part shows the number with General', () => {
    expect(caption(header('', 14, false))).toEqual(['45000']);
  });
});

describe('headerEditRejection', () => {
  const before = open(tablePreviewWorkbook());
  const ITEMS = sheetPartOf(before, 'Items');
  const LOG = sheetPartOf(before, 'Log');
  const edit = (
    pkg: XlsxPackage,
    sheet: string,
    ref: string,
    value: string | number
  ): XlsxPackage => {
    const value_ =
      typeof value === 'number'
        ? { type: 'number' as const, value }
        : { type: 'string' as const, value };
    const r = applyOps(pkg, [{ op: 'setCellValue', sheet, ref, value: value_ }]);
    if (!r.ok) throw new Error(r.rejection.detail);
    return r.pkg;
  };

  test('an edit outside the header rows compares no cell', () => {
    const after = edit(before, 'Items', 'B3', 9);
    const { result, work } = measure(() => headerEditRejection(before, after, [ITEMS, LOG]));
    expect(result).toBeUndefined();
    // Two tables on `Items`, each with an unchanged header row element; `Log` has no table.
    expect(work).toEqual({ headerTablesChecked: 2 });
  });

  test('a header cell that no longer stores its column name refuses', () => {
    const after = edit(before, 'Items', 'B1', 'Quantity');
    const { result, work } = measure(() => headerEditRejection(before, after, [ITEMS]));
    expect([result?.code, result?.subject]).toEqual(['table-header', 'Items!B1']);
    expect(work).toEqual({ headerTablesChecked: 1, headerCellsCompared: 1 });
    expect(headerEditRejection(before, edit(before, 'Items', 'G1', 9), [ITEMS])?.subject).toBe(
      'Items!G1'
    );
  });

  test('a header cell written again with its column name, and a mismatch from the file', () => {
    const same = measure(() =>
      headerEditRejection(before, edit(before, 'Items', 'B1', 'Qty'), [ITEMS])
    );
    // Row 1 changed for both tables, but only `B1` is a new cell element.
    expect(same).toEqual({
      result: undefined,
      work: { headerTablesChecked: 2, headerCellsCompared: 1 },
    });
    const fileMismatch = edit(before, 'Items', 'B1', 'Quantity');
    expect(
      headerEditRejection(fileMismatch, edit(fileMismatch, 'Items', 'A3', 'Pear'), [ITEMS])
    ).toBeUndefined();
    expect(
      headerEditRejection(before, edit(before, 'Items', 'A3', 'Pear'), ['/xl/missing.xml'])
    ).toBeUndefined();
  });
});
