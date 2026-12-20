// A table column's name (CT_TableColumn, ECMA-376 Part 1, 18.5.1.3) does
// not represent all of its header cell (CT_Cell, 18.3.1.4).
import { expect, test } from 'bun:test';
import { strFromU8, unzipSync } from 'fflate';
import { readXlsx } from '../package/package.ts';
import { saveXlsx } from '../package-write/save.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import { fruitWorkbook, fruitXml, open, tablesOn } from './table-edit-helpers.ts';

function withHeader(name: string, content: string) {
  const wb = fruitWorkbook({ table: fruitXml().replace('name="Qty"', `name="${name}"`) });
  const [sheet, ...others] = wb.sheets;
  const rows = sheet!.rows.replace(/<c r="B1"[^>]*>.*?<\/c>/, `<c r="B1" ${content}</c>`);
  return new WorkbookDocumentStore(open({ ...wb, sheets: [{ ...sheet!, rows }, ...others] }));
}

const rename = (name: string) =>
  ({ op: 'renameTableColumn', sheet: 'S', table: 'Fruit', column: 5, name }) as const;
for (const [kind, name, header] of [
  [
    'formatted runs',
    'Qty',
    't="inlineStr"><is><r><rPr><b/></rPr><t>Q</t></r><r><t>ty</t></r></is>',
  ],
  ['number', '42', 't="n"><v>42</v>'],
  ['boolean', 'TRUE', 't="b"><v>1</v>'],
  ['formula', '42', 't="n"><f>40+2</f><v>42</v>'],
] as const)
  test(`repeating a column name keeps its header with ${kind}`, () => {
    const store = withHeader(name, header);
    const pkg = store.package;
    const revision = store.revision;
    expect(store.transact([rename(name)]).ok).toBe(true);
    expect(store.package).toBe(pkg);
    expect(store.revision).toBe(revision);
    expect(store.canUndo).toBe(false);
    const saved = saveXlsx(store.package);
    const read = readXlsx(saved);
    if (!read.ok) throw new Error(JSON.stringify(read.error));
    expect(tablesOn(read.pkg, 'S')[0]!.columns[1]!.name).toBe(name);
    expect(strFromU8(unzipSync(saved)['xl/worksheets/sheet1.xml']!)).toContain(
      `<c r="B1" ${header}</c>`
    );
  });

test('renaming a column that holds a header formula refuses the whole edit', () => {
  const store = withHeader('42', 't="n"><f>40+2</f><v>42</v>');
  const pkg = store.package;
  expect(
    store.transact([
      { op: 'setCellValue', sheet: 'S', ref: 'B2', value: { type: 'number', value: 11 } },
      rename('Count'),
    ])
  ).toMatchObject({ ok: false, rejection: { code: 'table-headers-invalid', subject: 'S!B1' } });
  expect(store.package).toBe(pkg);
  expect(store.canUndo).toBe(false);
});
