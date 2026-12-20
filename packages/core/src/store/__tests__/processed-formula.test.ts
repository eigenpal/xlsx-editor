// A cell formula inside an `mc:ProcessContent` wrapper (ECMA-376 Part 3, 7.2, 7.3): a consumer
// that unwraps the wrapper reads the `x:f` as the cell's formula (9.2), so the engine counts it as
// a formula (`cellMayHoldFormula`). An edit then marks the workbook for a full calculation on load
// (design D3; `x:calcPr/@fullCalcOnLoad`, 18.2.2), the stored value shows as a formula result, a
// value edit of the cell is refused, and a structural edit that would change its text is refused.

import { describe, expect, test } from 'bun:test';
import { buildXlsx, type FixtureWorkbook } from '../../../../../scripts/fixtures/builder.ts';
import { sheetStale, cellValue } from '../../cascade/values.ts';
import { readXlsx, xmlPartOf, type XlsxPackage } from '../package/package.ts';
import { attr, child } from '../package/query.ts';
import { saveXlsx } from '../package-write/save.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { WorkbookOp } from '../store/ops.ts';
import { cellMayHoldFormula, wrappedFormulas } from '../workbook/cell-formula.ts';
import { cellKey, sheetIndex } from '../workbook/sheet-index.ts';
import { sheetByName, workbookIndex } from '../workbook/workbook-index.ts';
import { fruitWorkbook } from './table-edit-helpers.ts';

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const processed = (inner: string) =>
  `<add:wrapper xmlns:add="urn:example:added" xmlns:mc="${MC}" mc:Ignorable="add" ` +
  `mc:ProcessContent="add:wrapper">${inner}</add:wrapper>`;

/** The `Fruit` workbook with `S!D1` (its only formula) and `Plain!B1` replaced. */
function book(d1: string, b1?: string): XlsxPackage {
  const wb = fruitWorkbook();
  const sheets = wb.sheets.map((s, i) => {
    if (i === 0) return { ...s, rows: s.rows.replace(/<c r="D1".*?<\/c>/, d1) };
    if (i === 1 && b1) return { ...s, rows: s.rows.replace('</row>', `${b1}</row>`) };
    return s;
  });
  const read = readXlsx(buildXlsx({ ...wb, sheets } as FixtureWorkbook));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

const fullCalc = (pkg: XlsxPackage) =>
  attr(child(xmlPartOf(pkg, workbookIndex(pkg)!.mainPart)!.root, 'x:calcPr'), 'fullCalcOnLoad');

function cellOf(pkg: XlsxPackage, sheet: string, row: number, col: number) {
  const index = workbookIndex(pkg)!;
  const part = xmlPartOf(pkg, sheetByName(index, sheet)!.partName)!;
  return { index, part, cell: sheetIndex(part).cells.get(cellKey(row, col))?.el };
}

const D1_FORMULA = `<c r="D1">${processed('<f>SUM(B2:B3)</f>')}<v>8</v></c>`;
const D1_NOTE = `<c r="D1">${processed('<add:note/>')}<v>8</v></c>`;
const renameQty: WorkbookOp = {
  op: 'renameTableColumn',
  sheet: 'S',
  table: 'Fruit',
  column: 5,
  name: 'Count',
};

describe('a formula that only a processed wrapper holds', () => {
  test('an edit marks the workbook for a full calculation, also after save and reopen', () => {
    const store = new WorkbookDocumentStore(book(D1_FORMULA));
    expect(fullCalc(store.package)).toBeUndefined();
    expect(store.transact([renameQty]).ok).toBe(true);
    expect(fullCalc(store.package)).toBe('1');
    const reopened = readXlsx(saveXlsx(store.package));
    if (!reopened.ok) throw new Error(reopened.error.reason);
    expect(fullCalc(reopened.pkg)).toBe('1');
    const { cell } = cellOf(reopened.pkg, 'S', 0, 3);
    expect(cell && cellMayHoldFormula(cell)).toBe(true);
  });

  test('the control: a processed note holds no formula, and the flag stays unset', () => {
    const store = new WorkbookDocumentStore(book(D1_NOTE));
    expect(store.transact([renameQty]).ok).toBe(true);
    expect(fullCalc(store.package)).toBeUndefined();
  });

  test('the stored value is a formula result, stale after the edit', () => {
    const before = book(D1_FORMULA);
    const read = (pkg: XlsxPackage) => {
      const { index, part, cell } = cellOf(pkg, 'S', 0, 3);
      return cellValue(pkg, index, cell!, sheetStale(index, part.root));
    };
    expect(read(before)).toMatchObject({ value: { kind: 'number', value: 8 }, formula: true });
    expect(read(before).stale).toBe(false);
    const store = new WorkbookDocumentStore(before);
    expect(store.transact([renameQty]).ok).toBe(true);
    expect(read(store.package)).toMatchObject({ formula: true, stale: true });
    // The control: a note leaves a plain stored value.
    expect(read(book(D1_NOTE))).toMatchObject({ formula: false, stale: false });
  });

  test('a value edit of the cell is refused, and the formula stays', () => {
    const store = new WorkbookDocumentStore(book(D1_FORMULA));
    const before = store.package;
    const result = store.transact([
      { op: 'setCellValue', sheet: 'S', ref: 'D1', value: { type: 'number', value: 1 } },
    ]);
    expect(result.ok ? 'ok' : result.rejection.code).toBe('cell-alternate-content');
    expect(store.package).toBe(before);
  });

  test('a structural edit that changes its text is refused; one that keeps it goes on', () => {
    const insert: WorkbookOp = { op: 'insertRows', sheet: 'Plain', start: 1, count: 1 };
    const moves = new WorkbookDocumentStore(
      book(D1_NOTE, `<c r="B1">${processed('<f>SUM(A1)</f>')}<v>1</v></c>`)
    );
    expect(wrappedFormulas(cellOf(moves.package, 'Plain', 0, 1).cell!)).toHaveLength(1);
    const before = moves.package;
    const moved = moves.transact([insert]);
    expect(moved.ok ? 'ok' : `${moved.rejection.code} ${moved.rejection.subject}`).toBe(
      'structure-blocked Plain!B1'
    );
    expect(moves.package).toBe(before);
    const keeps = new WorkbookDocumentStore(
      book(D1_NOTE, `<c r="B1">${processed('<f>1+1</f>')}<v>2</v></c>`)
    );
    const kept = keeps.transact([insert]);
    expect(kept.ok ? 'ok' : kept.rejection.code).toBe('ok');
    const { cell } = cellOf(keeps.package, 'Plain', 1, 1);
    expect(cell && cellMayHoldFormula(cell)).toBe(true);
  });
});
