// Rows and cells that a reader can unwrap (ECMA-376 Part 3, 7.3, 9.2 and 9.4): an element of
// another namespace inside `x:sheetData` or `x:row` can wrap a row or cell. Ignorable notes that
// cannot unwrap to a row or cell survive edits, even when they use SpreadsheetML text.
import { describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, xmlPartOf } from '../package/package.ts';
import { saveXlsx } from '../package-write/save.ts';
import { serializeXmlPart } from '../package-write/serialize.ts';
import { parseXmlPart } from '../package/tree.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import { indexedCellRows, sheetIndex } from '../workbook/sheet-index.ts';

const X = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const DECL = `xmlns:mc="${MC}" xmlns:u="urn:example" mc:Ignorable="u"`;
const keep = (body: string) => `<u:keep ${DECL} mc:ProcessContent="u:keep">${body}</u:keep>`;
const note = (body: string) => `<u:note ${DECL}>${body}</u:note>`;
const LABEL = note('<u:label>example</u:label>');
const indexOf = (data: string) => {
  const read = parseXmlPart(
    '/xl/worksheets/sheet1.xml',
    `<worksheet xmlns="${X}"><sheetData>${data}</sheetData></worksheet>`
  );
  if (!read.ok) throw new Error('xml');
  return sheetIndex(read.part);
};
const codes = (data: string) => indexOf(data).problems.map((p) => p.code);

test('indexed rows skip gaps and return stored cells in column order', () => {
  const view = indexOf(
    '<row r="2"><c r="B2"/><c r="D2"/></row><row r="5"/><row r="1048576"><c r="XFD1048576" s="1"/></row>'
  );
  const read = (a: number, b: number) =>
    Array.from(indexedCellRows(view, a, b)!, (cells) => cells.map((c) => [c.row, c.col]));
  expect(read(0, 1048575)).toEqual([
    [
      [1, 1],
      [1, 3],
    ],
    [[1048575, 16383]],
  ]);
  expect(read(1, 1)).toEqual([
    [
      [1, 1],
      [1, 3],
    ],
  ]);
  expect(read(2, 1048574)).toEqual([]);
  expect(read(1048575, 1)).toEqual([]);
  expect(indexedCellRows({ ...view }, 0, 7)).toBeUndefined();
});

describe('content in an element that a reader can unwrap', () => {
  test('a row or a cell inside such an element is wrapped content', () => {
    expect(codes(keep('<row r="1"><c r="A1"><v>1</v></c></row>'))).toEqual(['wrapped-content']);
    expect(codes(`<row r="1">${keep('<c r="A1"><v>1</v></c>')}</row>`)).toEqual([
      'wrapped-content',
    ]);
    expect(codes(keep(keep('<row r="1"/>')))).toEqual(['wrapped-content']);
    // A row under a nested element of another namespace, and a wrapper under one.
    expect(codes(note('<u:inner><row r="1"/></u:inner>'))).toEqual(['wrapped-content']);
    expect(
      codes(
        note(`<mc:AlternateContent><mc:Fallback><row r="1"/></mc:Fallback></mc:AlternateContent>`)
      )
    ).toEqual(['wrapped-content']);
  });

  test('an element of other namespaces only, and plain rows, have no problem (control)', () => {
    expect(codes('<u:mark xmlns:u="urn:example"/><row r="1"><c r="A1"><v>1</v></c></row>')).toEqual(
      []
    );
    expect(codes(`${LABEL}<row r="1"><c r="A1"><v>1</v></c></row>`)).toEqual([]);
    expect(codes(`<row r="1"><c r="A1"><v>1</v></c>${LABEL}</row>`)).toEqual([]);
    expect(indexOf(`${LABEL}<row r="1"><c r="A1"><v>1</v></c></row>`).cells.size).toBe(1);
  });

  test('an edit of a sheet with a note keeps the note, and a wrapped row refuses (control)', () => {
    const edit = (rows: string) => {
      const read = readXlsx(buildXlsx({ sheets: [{ name: 'S', rows }] }));
      if (!read.ok) throw new Error('read');
      const store = new WorkbookDocumentStore(read.pkg);
      const done = store.transact([
        { op: 'setCellValue', sheet: 'S', ref: 'E2', value: { type: 'number', value: 13 } },
      ]);
      const saved = readXlsx(saveXlsx(store.saveCopy()));
      if (!saved.ok) throw new Error('save');
      const part = xmlPartOf(saved.pkg, '/xl/worksheets/sheet1.xml');
      return { ok: done.ok, kept: part ? serializeXmlPart(part).includes('example') : false };
    };
    const cells = [c('A1', 1), c('B1', 2, { f: 'A1+1' })];
    for (const body of [
      '<u:label>example</u:label>',
      '<t>example</t>',
      '<is><t>example</t></is>',
      '<v>example</v>',
      '<u:inner><is><t>example</t></is></u:inner>',
    ]) {
      const annotation = note(body);
      expect(edit(annotation + row(1, cells))).toEqual({ ok: true, kept: true });
      expect(edit(row(1, [cells[0]!, annotation, cells[1]!]))).toEqual({ ok: true, kept: true });
    }
    // Stop at a SpreadsheetML parent, but keep looking at paths through other namespaces.
    expect(codes(note('<is><row r="2"/></is>'))).toEqual([]);
    expect(codes(note('<u:inner><row r="2"/></u:inner><v>example</v>'))).toEqual([
      'wrapped-content',
    ]);
    expect(codes(row(1, [note('<u:inner><c r="A1"/></u:inner><t>example</t>')]))).toEqual([
      'wrapped-content',
    ]);
    expect(edit(keep(row(1, cells))).ok).toBe(false);
  });
});
