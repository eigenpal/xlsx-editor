// The cell text of a header must be complete before a table takes the name.
// ECMA-376 Part 1, 18.4.4, 18.4.8, 18.4.9 and 18.5.1.3. Part 3, 7.3 and 9.2.
import { expect, test } from 'bun:test';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import { fruitWorkbook, fruitXml, open, tablesOn } from './table-edit-helpers.ts';

const wrap = (xml: string) =>
  '<add:wrapper xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
  'xmlns:add="urn:example:added" mc:Ignorable="add" mc:ProcessContent="add:wrapper">' +
  xml +
  '</add:wrapper>';
const north = '<r><t>North</t></r>';
const tags = '<r><t>Tags</t></r>';
const item = '<si><t>NorthTags</t></si>';
const other = '<si><t>OtherTag</t></si>';
const cases = [
  { label: 'inline', inline: north + tags },
  { label: 'shared', strings: ['<si>' + north + tags + '</si>'] },
  { label: 'inline run', inline: wrap(north) + tags, hidden: true },
  { label: 'shared run', strings: ['<si>' + wrap(north) + tags + '</si>'], hidden: true },
  { label: 'inline run text', inline: '<r>' + wrap('<t>North</t>') + '</r>' + tags, hidden: true },
  { label: 'shared order', strings: [item, other] },
  { label: 'wrapped item', strings: [wrap(item), other], hidden: true },
];

for (const op of [
  { op: 'createTable', sheet: 'S', name: 'Notes', ref: 'C1:C3', hasHeaders: true },
  { op: 'resizeTable', sheet: 'S', table: 'Fruit', ref: 'A1:C3' },
] as const) {
  for (const sample of cases) {
    test(`${op.op} reads complete headers or refuses: ${sample.label}`, () => {
      const fixture = fruitWorkbook();
      const cell = sample.inline
        ? '<c r="C1" t="inlineStr"><is>' + sample.inline + '</is></c>'
        : '<c r="C1" t="s"><v>0</v></c>';
      const sheets = fixture.sheets.map((sheet, i) =>
        i
          ? sheet
          : {
              ...sheet,
              rows: sheet.rows.replace(/<c r="C1".*?<\/c>/, cell),
            }
      );
      const pkg = open({
        ...fixture,
        sheets,
        ...(sample.strings && { rawStrings: sample.strings }),
      });
      const store = new WorkbookDocumentStore(pkg);
      const result = store.transact([op]);
      if (sample.hidden) {
        expect(result.ok ? 'accepted' : result.rejection.code).toBe('table-headers-invalid');
        expect(store.package).toBe(pkg);
        expect(store.revision).toBe(0);
        return;
      }
      expect(result.ok).toBe(true);
      const last = () => tablesOn(store.package, 'S').at(-1)?.columns.at(-1)?.name;
      expect(last()).toBe('NorthTags');
      expect(store.undo().ok).toBe(true);
      expect(last()).toBe('Qty');
      expect(store.redo().ok).toBe(true);
      expect(last()).toBe('NorthTags');
    });
  }
}

for (const name of ['Note', 'note', 'Different']) {
  test(`growth refuses a retained caption that disagrees with B1: ${name}`, () => {
    const table = fruitXml().replace('name="Qty"', 'name="' + name + '"');
    const pkg = open(fruitWorkbook({ table }));
    const store = new WorkbookDocumentStore(pkg);
    const result = store.transact([
      { op: 'resizeTable', sheet: 'S', table: 'Fruit', ref: 'A1:C3' },
    ]);
    expect(result.ok ? 'accepted' : result.rejection.code).toBe('table-headers-invalid');
    expect(store.package).toBe(pkg);
    expect(store.revision).toBe(0);
    expect(tablesOn(store.package, 'S')[0]?.columns.map((col) => col.name)).toEqual(['Item', name]);
  });
}
