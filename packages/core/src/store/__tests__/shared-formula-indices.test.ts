// The group index on x:f is an unsigned integer (CT_CellFormula,
// ECMA-376 Part 1, 18.3.1.40). Keep the original attribute on untouched cells.
import { expect, test } from 'bun:test';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, xmlPartOf, type XlsxPackage } from '../package/package.ts';
import { attr, child } from '../package/query.ts';
import { saveXlsx } from '../package-write/save.ts';
import { sharedFormulaText } from '../store/shared-formulas.ts';
import { cellKey, sheetIndex } from '../workbook/sheet-index.ts';
import { sharedIndexKey } from '../workbook/shared-index.ts';
import { cell, formulaOf, op, storeOf } from './structure-helpers.ts';

function pair(master: string, child: string, text = 'A1*2', own = '') {
  return storeOf({
    sheets: [
      {
        name: 'T',
        rows: row(1, [
          c('A1', 2),
          c('B1', 4),
          `<c r="C1"><f t="shared" si="${master}" ref="C1:D1">${text}</f><v>4</v></c>`,
          `<c r="D1"><f t="shared" si="${child}">${own}</f><v>8</v></c>`,
          '<c r="E1"><f t="shared" si="9" ref="E1:F1">A1+1</f><v>3</v></c>',
          '<c r="F1"><f t="shared" si="09"/><v>5</v></c>',
        ]),
      },
    ],
  });
}
test.each(['', '99'])(
  'the master overrides child text %s and escaped references move once',
  (own) => {
    const s = pair('7', '07', '_x0041_1&amp;"_x005F_x0041_"', own);
    const moved = 'B1&"_x005F_x0041_"';
    expect(displayed(s.package, 3)).toBe(moved);
    expect(s.transact([write]).ok).toBe(true);
    expect(formulaOf(reopen(s.package), 'T', 'D1')).toBe(moved);
    expect(s.undo().ok).toBe(true);
    expect(displayed(reopen(s.package), 3)).toBe(moved);
    expect(s.redo().ok).toBe(true);
    expect(formulaOf(reopen(s.package), 'T', 'D1')).toBe(moved);
  }
);
test('a structural edit moves escaped references in the group and keeps literal text', () => {
  const s = pair('7', '07', '_x0041_1&amp;"_x005F_x0041_"');
  expect(s.transact([op('insertRows', 'T', 1)])).toMatchObject({ ok: true });
  const after = reopen(s.package);
  expect(formulaOf(after, 'T', 'C2')).toBe('A2&"_x005F_x0041_"');
  const sheet = xmlPartOf(after, '/xl/worksheets/sheet1.xml')!;
  expect(sharedFormulaText(sheet, sheetIndex(sheet).cells.get(cellKey(1, 3))!)).toBe(
    'B2&"_x005F_x0041_"'
  );
});
test('a formula with t shared and no si uses its own text', () => {
  const s = storeOf({
    sheets: [
      { name: 'T', rows: row(1, [c('A1', 2), '<c r="B1"><f t="shared">A1*2</f><v>4</v></c>']) },
    ],
  });
  expect(displayed(s.package, 1)).toBe('A1*2');
  expect(displayed(reopen(s.package), 1)).toBe('A1*2');
});
const write = {
  op: 'setCellValue',
  sheet: 'T',
  ref: 'C1',
  value: { type: 'number', value: 6 },
} as const;
function reopen(pkg: XlsxPackage) {
  const read = readXlsx(saveXlsx(pkg));
  if (!read.ok) throw new Error('saved workbook did not open');
  return read.pkg;
}
function group(pkg: XlsxPackage, ref: string) {
  return attr(child(cell(pkg, 'T', ref), 'x:f'), 'si');
}
function displayed(pkg: XlsxPackage, col: number) {
  const sheet = xmlPartOf(pkg, '/xl/worksheets/sheet1.xml')!;
  return sharedFormulaText(sheet, sheetIndex(sheet).cells.get(cellKey(0, col))!);
}
test.each([
  ['7', '07'],
  ['007', '7'],
  ['+7', ' 7 '],
  ['0', '-0'],
  ['4294967295', '04294967295'],
])(
  'the shared group %s / %s keeps its relative formula through save, undo and redo',
  (master, member) => {
    const s = pair(master, member);
    expect(displayed(s.package, 3)).toBe('B1*2');
    expect(s.transact([write]).ok).toBe(true);
    function checkIndependent() {
      const saved = reopen(s.package);
      expect(group(saved, 'D1')).toBeUndefined();
      expect(formulaOf(saved, 'T', 'D1')).toBe('B1*2');
      expect(group(saved, 'F1')).toBe('09');
      expect(displayed(saved, 5)).toBe('B1+1');
    }
    checkIndependent();
    expect(s.undo().ok).toBe(true);
    const undo = reopen(s.package);
    expect(group(undo, 'C1')).toBe(master);
    expect(group(undo, 'D1')).toBe(member);
    expect(displayed(undo, 3)).toBe('B1*2');
    expect(s.redo().ok).toBe(true);
    checkIndependent();
  }
);
test.each(['4294967296', '-1', '1.0', '1e0', '+', '7 8', '0x7', ''])(
  'an unreadable group %s blocks a master edit',
  (raw) => {
    expect(sharedIndexKey(raw)).toBeUndefined();
    const s = pair('7', raw);
    const pkg = s.package;
    expect(s.transact([write]).ok).toBe(false);
    expect(s.package).toBe(pkg);
    expect(s.revision).toBe(0);
  }
);
test('a master with embedded content cannot replace a child with partial text', () => {
  const s = pair('7', '07', 'A1<more xmlns="urn:fixture"/>*2');
  const pkg = s.package;
  expect(displayed(pkg, 3)).toBeUndefined();
  expect(s.transact([write]).ok).toBe(false);
  expect(s.package).toBe(pkg);
});
