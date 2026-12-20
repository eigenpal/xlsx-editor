// Rows and cells that a wrapper holds (change `workbook-table-editing`, task 2.1). `x:sheetData`
// (`CT_SheetData`, ECMA-376 Part 1, 18.3.1.80) holds only `x:row`, and `x:row` (`CT_Row`,
// 18.3.1.73) only `x:c` and `x:extLst`. An element of an ignorable namespace that
// `mc:ProcessContent` names (Part 3, 7.3) is unwrapped, so its rows and cells count (9.2), and
// `mc:AlternateContent` (7.5) can hold them too. The sheet index cannot place them, so every
// table edit of that sheet is refused before it writes: a clear would leave a wrapped value, a
// header write would miss a wrapped header cell, and a formula check would miss a formula.

import { describe, expect, test } from 'bun:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { buildXlsx } from '../../../../../scripts/fixtures/builder.ts';
import {
  canonicalPackageFingerprint,
  readXlsx,
  xmlPartOf,
  type XlsxPackage,
} from '../package/package.ts';
import { saveXlsx } from '../package-write/save.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { WorkbookOp } from '../store/ops.ts';
import { sheetIndex } from '../workbook/sheet-index.ts';
import { cellText, fruitWorkbook, sheetPart, tablesOn } from './table-edit-helpers.ts';

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const ADD = 'urn:example:added';
/** The wrappers of a row or a cell. */
const WRAPPERS: Readonly<Record<string, (x: string) => string>> = {
  'mc:ProcessContent': (x) =>
    `<add:wrapper xmlns:mc="${MC}" xmlns:add="${ADD}" mc:Ignorable="add" mc:ProcessContent="add:wrapper">${x}</add:wrapper>`,
  'mc:AlternateContent': (x) =>
    `<mc:AlternateContent xmlns:mc="${MC}" xmlns:fo="urn:example:opt"><mc:Choice Requires="fo"/><mc:Fallback>${x}</mc:Fallback></mc:AlternateContent>`,
  // An ignorable element that no `mc:ProcessContent` names is ignored with its content (9.2),
  // but the index does not read the declarations, so it is refused too.
  ignorable: (x) =>
    `<add:wrapper xmlns:mc="${MC}" xmlns:add="${ADD}" mc:Ignorable="add">${x}</add:wrapper>`,
};

/** The fruit workbook, with `edit` applied to the text of the worksheet part `sheet`. */
function edited(
  edit: (xml: string) => string,
  sheet = 'xl/worksheets/sheet1.xml',
  changes = true
): XlsxPackage {
  const files = unzipSync(buildXlsx(fruitWorkbook()));
  const text = strFromU8(files[sheet]!);
  const next = edit(text);
  if (changes) expect(next).not.toBe(text);
  files[sheet] = strToU8(next);
  const read = readXlsx(zipSync(files));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}
const wrapCell = (wrap: (x: string) => string) => (xml: string) =>
  xml.replace(/<c r="B3"[^>]*>.+?<\/c>/, (m) => wrap(m));
const wrapRow = (wrap: (x: string) => string) => (xml: string) =>
  xml.replace(/<row r="3"[^>]*>.+?<\/row>/, (m) => wrap(m));

const S = { sheet: 'S', table: 'Fruit' } as const;
const OPS: Readonly<Record<string, WorkbookOp>> = {
  deleteTable: { op: 'deleteTable', ...S, confirm: 'delete-values' },
  convertTableToRange: { op: 'convertTableToRange', ...S },
  appendTableRows: { op: 'appendTableRows', ...S, count: 1 },
  renameTableColumn: { op: 'renameTableColumn', ...S, column: 5, name: 'Count' },
  resizeTable: { op: 'resizeTable', ...S, ref: 'A1:C3' },
  renameTable: { op: 'renameTable', ...S, name: 'Food' },
  createTable: { op: 'createTable', sheet: 'S', ref: 'C1:C3', name: 'Notes', hasHeaders: true },
  setCellValue: { op: 'setCellValue', sheet: 'S', ref: 'B2', value: { type: 'number', value: 4 } },
};

function outcome(pkg: XlsxPackage, op: WorkbookOp): string {
  const store = new WorkbookDocumentStore(pkg);
  const before = canonicalPackageFingerprint(store.package);
  const r = store.transact([op]);
  if (r.ok) return 'ok';
  expect(canonicalPackageFingerprint(store.package)).toBe(before);
  return r.rejection.code;
}

describe('a wrapped row or cell of the table sheet', () => {
  test('the plain control: each edit passes, and the removal clears B3', () => {
    const pkg = edited((x) => x, undefined, false);
    for (const [name, op] of Object.entries(OPS))
      expect([name, outcome(pkg, op)]).toEqual([name, 'ok']);
    const store = new WorkbookDocumentStore(pkg);
    expect(store.transact([OPS.deleteTable!]).ok).toBe(true);
    expect(cellText(store.package, 'S', 2, 1)).toBeUndefined();
  });

  for (const [form, wrapOf] of [
    ['cell', wrapCell],
    ['row', wrapRow],
  ] as const)
    for (const [kind, wrap] of Object.entries(WRAPPERS))
      test(`a ${form} in ${kind}: the index has a problem, and each edit of the sheet is refused`, () => {
        const pkg = edited(wrapOf(wrap));
        const index = sheetIndex(xmlPartOf(pkg, sheetPart(pkg, 'S'))!);
        expect(index.problems.map((p) => p.code)).toEqual(['wrapped-content']);
        for (const [name, op] of Object.entries(OPS))
          expect([name, outcome(pkg, op)]).toEqual([name, 'invalid-sheet']);
        // The table and the wrapped value stay, also after a save and reopen.
        const read = readXlsx(saveXlsx(pkg));
        if (!read.ok) throw new Error(JSON.stringify(read.error));
        expect(tablesOn(read.pkg, 'S').map((t) => t.displayName)).toEqual(['Fruit']);
        expect(strFromU8(unzipSync(saveXlsx(read.pkg))['xl/worksheets/sheet1.xml']!)).toContain(
          '<c r="B3"><v>5</v></c>'
        );
      });

  test('the refusal names the sheet and the problem', () => {
    const store = new WorkbookDocumentStore(edited(wrapRow(WRAPPERS['mc:ProcessContent']!)));
    const r = store.transact([OPS.deleteTable!]);
    expect(r.ok ? undefined : [r.rejection.subject, r.rejection.detail]).toEqual([
      'S',
      'S: wrapped-content at ?',
    ]);
  });
});

describe('a sheet with no formula, whose index has a problem', () => {
  // With no formula on the sheet, the reference check reads none of its cells, so the table op
  // itself refuses a sheet whose index does not place each cell.
  const noFormula = (xml: string) => xml.replace('<f>SUM(B2:B3)</f>', '');
  const FORMS: Readonly<Record<string, (xml: string) => string>> = {
    'a row in mc:ProcessContent': (xml) => wrapRow(WRAPPERS['mc:ProcessContent']!)(noFormula(xml)),
    'a duplicate cell': (xml) =>
      noFormula(xml).replace(
        '<c r="B3"><v>5</v></c>',
        '<c r="B3"><v>5</v></c><c r="B3"><v>6</v></c>'
      ),
    'a duplicate row': (xml) =>
      noFormula(xml).replace(
        /(<row r="3"[^>]*>.+?<\/row>)/,
        '$1<row r="3"><c r="B3"><v>7</v></c></row>'
      ),
    'a cell in another row': (xml) =>
      noFormula(xml).replace(
        '<c r="B3"><v>5</v></c>',
        '<c r="B3"><v>5</v></c><c r="C9"><v>6</v></c>'
      ),
  };
  test('the plain control removes the table and clears its values', () => {
    const store = new WorkbookDocumentStore(edited(noFormula));
    expect(store.transact([OPS.deleteTable!]).ok).toBe(true);
    expect(cellText(store.package, 'S', 2, 1)).toBeUndefined();
  });
  for (const [form, edit] of Object.entries(FORMS))
    test(form, () => {
      const pkg = edited(edit);
      for (const name of ['deleteTable', 'convertTableToRange', 'renameTableColumn', 'renameTable'])
        expect([name, outcome(pkg, OPS[name]!)]).toEqual([name, 'invalid-sheet']);
    });
});

describe('a wrapped formula of another sheet', () => {
  // `Plain` (sheet2) gets a formula in A1. A wrapped one cannot be read, so an edit that can
  // change what it names is refused, whatever it names.
  const withFormula = (formula: string, wrap?: (x: string) => string) =>
    edited(
      (xml) =>
        xml.replace(/<c r="A1"[^>]*>.+?<\/c>/, () => {
          const cell = `<c r="A1"><f>${formula}</f><v>8</v></c>`;
          return wrap ? wrap(cell) : cell;
        }),
      'xl/worksheets/sheet2.xml'
    );
  test('a plain formula is read: one that names the table refuses, another passes', () => {
    expect(outcome(withFormula('SUM(Fruit[Qty])'), OPS.renameTable!)).toBe('table-reference');
    expect(outcome(withFormula('SUM(Plain!$B$1)'), OPS.renameTable!)).toBe('ok');
  });
  for (const [kind, wrap] of Object.entries(WRAPPERS))
    test(`a formula in ${kind} refuses the edits that can change what it names`, () => {
      for (const formula of ['SUM(Fruit[Qty])', 'SUM(Plain!$B$1)']) {
        const pkg = withFormula(formula, wrap);
        for (const name of [
          'renameTable',
          'renameTableColumn',
          'deleteTable',
          'convertTableToRange',
        ])
          expect([formula, name, outcome(pkg, OPS[name]!)]).toEqual([
            formula,
            name,
            'table-reference',
          ]);
        // An append adds table rows, and a `#This Row` reference in the unread cell can name
        // one of them (`references.ts`), so it refuses as a resize to the same range does.
        expect(outcome(pkg, OPS.appendTableRows!)).toBe('table-reference');
      }
    });
});
