// A table reference list belongs to the worksheet, before only its extension list.
// ECMA-376 Part 1, 18.3.1.99, 18.3.1.95 and 18.3.1.88. Part 3, 7.3, 7.5, 9.2 and 9.3.
import { expect, test } from 'bun:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { buildXlsx } from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx } from '../package/package.ts';
import { saveXlsx } from '../package-write/save.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import { fruitWorkbook, tablesOn } from './table-edit-helpers.ts';

const ns =
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:add="urn:example:added"';
const wrap = {
  process: (s: string) =>
    '<add:wrapper ' +
    ns +
    ' mc:Ignorable="add" mc:ProcessContent="add:wrapper">' +
    s +
    '</add:wrapper>',
  choice: (s: string) =>
    '<mc:AlternateContent ' +
    ns +
    '><mc:Choice Requires="add">' +
    s +
    '</mc:Choice><mc:Fallback>' +
    s +
    '</mc:Fallback></mc:AlternateContent>',
};
const sheet = 'xl/worksheets/sheet3.xml';
const op = {
  op: 'createTable',
  sheet: 'Other',
  ref: 'A1:B2',
  name: 'Notes',
  hasHeaders: true,
} as const;
const ignored = '<ignoredErrors><ignoredError sqref="B1" numberStoredAsText="1"/></ignoredErrors>';

for (const [label, enclose] of Object.entries(wrap)) {
  for (const kind of ['nested', 'final', 'mixed', 'earlier']) {
    test(`new table parts, ${label}: ${kind}`, () => {
      const files = unzipSync(buildXlsx(fruitWorkbook()));
      const contents = strFromU8(files[sheet]!).replace(/<sheetViews>.+?<\/sheetViews>/, (group) =>
        enclose(group.replace('</sheetViews>', '<extLst/></sheetViews>'))
      );
      const tail =
        kind === 'nested'
          ? ''
          : enclose((kind === 'final' ? '' : ignored) + (kind === 'earlier' ? '' : '<extLst/>'));
      files[sheet] = strToU8(contents.replace('</worksheet>', tail + '</worksheet>'));
      const read = readXlsx(zipSync(files));
      if (!read.ok) throw new Error(read.error.reason);
      const store = new WorkbookDocumentStore(read.pkg);
      const result = store.transact([op]);
      if (kind === 'mixed') {
        expect(result.ok ? 'accepted' : result.rejection.code).toBe('table-unverified');
        expect(store.package).toBe(read.pkg);
        expect(store.revision).toBe(0);
        return;
      }
      expect(result.ok).toBe(true);
      for (let pass = 0; pass < 2; pass++) {
        const bytes = saveXlsx(store.package);
        const xml = strFromU8(unzipSync(bytes)[sheet]!);
        const at = xml.indexOf('<tableParts');
        expect(at).toBeGreaterThan(xml.indexOf('</sheetData>'));
        if (kind === 'final') expect(at).toBeLessThan(xml.lastIndexOf('<extLst'));
        if (kind === 'earlier') expect(at).toBeGreaterThan(xml.lastIndexOf('</ignoredErrors>'));
        const reopened = readXlsx(bytes);
        if (!reopened.ok) throw new Error(reopened.error.reason);
        expect(tablesOn(reopened.pkg, 'Other')[0]?.displayName).toBe('Notes');
        if (!pass) {
          expect(store.undo().ok).toBe(true);
          expect(tablesOn(store.package, 'Other')).toHaveLength(0);
          expect(store.redo().ok).toBe(true);
        }
      }
    });
  }
}
