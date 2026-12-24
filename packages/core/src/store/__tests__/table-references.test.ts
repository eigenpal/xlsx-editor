// The tables that a formula can name (`referenceTables`). ECMA-376 Part 1: `x:table` (`CT_Table`,
// 18.5.1.2), `x:tableColumn` (`CT_TableColumn`, 18.5.1.3) and `ST_TableType` (18.18.78).

import { expect, test } from 'bun:test';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import { referenceTables } from '../workbook/table-references.ts';
import { fruitWorkbook, fruitXml, open } from './table-edit-helpers.ts';

const read = (table?: string) => referenceTables(open(fruitWorkbook(table ? { table } : {})));

test('a table gives its name, its sheet, its row areas and its captions', () => {
  expect(read()).toEqual([
    {
      displayName: 'Fruit',
      sheet: 0,
      partName: '/xl/tables/table1.xml',
      range: [0, 0, 2, 1],
      headerRows: [0, 0],
      dataRows: [1, 2],
      columns: ['Item', 'Qty'],
    },
  ]);
  expect(read(fruitXml(' totalsRowCount="1"'))?.[0]).toMatchObject({
    dataRows: [1, 1],
    totalsRows: [2, 2],
  });
});

test('a problem of a format or a filter keeps the table', () => {
  for (const xml of [
    fruitXml(' dataDxfId="900"'),
    fruitXml(' headerRowCellStyle="No such style"'),
    fruitXml().replace('<autoFilter ref="A1:B3"/>', '<autoFilter ref="A2:B3"/>'),
  ])
    expect(read(xml)).toHaveLength(1);
});

test('a table with an uncertain place or caption is not listed', () => {
  const cases: Readonly<Record<string, string>> = {
    'an insert row': fruitXml(' insertRow="1"'),
    'an external source': fruitXml(' tableType="queryTable"'),
    'an XML source': fruitXml(' tableType="xml"'),
    'two header rows': fruitXml(' headerRowCount="2"'),
    'two totals rows': fruitXml(' totalsRowCount="2"'),
    'more rows than the range': fruitXml(' totalsRowCount="9"'),
    'a wide range': fruitXml('', 'A1:C3'),
    'one caption for two columns': fruitXml().replace('name="Qty"', 'name="Item"'),
    'a name that is a cell': fruitXml().replace('displayName="Fruit"', 'displayName="AB12"'),
  };
  for (const [name, xml] of Object.entries(cases)) expect([name, read(xml)]).toEqual([name, []]);
});

test('a table part with no readable name leaves no list', () => {
  for (const xml of ['<table', fruitXml().replace(' displayName="Fruit"', '')])
    expect(read(xml)).toBeUndefined();
});

test('a workbook without tables gives an empty list', () => {
  expect(referenceTables(open({ sheets: [{ name: 'S', rows: '' }] }))).toEqual([]);
});

test('a table edit of the session changes the list', () => {
  const store = new WorkbookDocumentStore(open(fruitWorkbook()));
  const resized = store.transact([{ op: 'appendTableRows', sheet: 'S', table: 'Fruit', count: 2 }]);
  expect(resized.ok).toBe(true);
  expect(referenceTables(store.package)?.[0]).toMatchObject({ dataRows: [1, 4] });
  expect(store.undo().ok).toBe(true);
  expect(referenceTables(store.package)?.[0]).toMatchObject({ dataRows: [1, 2] });
});
