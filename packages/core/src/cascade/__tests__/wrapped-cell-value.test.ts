// The cached value of a formula that an `mc:ProcessContent` wrapper holds. ECMA-376 Part 3: an
// element of an ignorable namespace (7.2) that `mc:ProcessContent` (7.3) names is unwrapped, so
// its `x:f` and `x:v` (`CT_CellFormula`, Part 1, 18.3.1.40; `x:v`, 18.3.1.96) become the formula
// and the value of the cell (9.2). The value shows as stored, as for a direct or an alternate
// formula (approximation `wrapped-formula-values`). The formula bar shows no text from such a
// wrapper.

import { describe, expect, test } from 'bun:test';
import { buildXlsx } from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, xmlPartOf, type XlsxPackage } from '../../store/package/package.ts';
import { saveXlsx } from '../../store/package-write/save.ts';
import { wrappedFormula } from '../../store/workbook/cell-formula.ts';
import { cellKey, sheetIndex } from '../../store/workbook/sheet-index.ts';
import { sheetByName, workbookIndex } from '../../store/workbook/workbook-index.ts';
import { cellValue, sheetStale, type ResolvedValue } from '../values.ts';

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const wrap = (body: string, prefix = 'mc') =>
  `<add:wrapper xmlns:add="urn:example:added" xmlns:${prefix}="${MC}" ${prefix}:Ignorable="add" ${prefix}:ProcessContent="add:wrapper">${body}</add:wrapper>`;
const alt = (choice: string, fallback: string) =>
  `<mc:AlternateContent xmlns:mc="${MC}" xmlns:foo="urn:example:opt"><mc:Choice Requires="foo">${choice}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`;

function open(bytes: Uint8Array): XlsxPackage {
  const r = readXlsx(bytes);
  if (!r.ok) throw new Error(JSON.stringify(r.error));
  return r.pkg;
}

/** The value of `A1` and the formula bar `x:f` of a sheet whose `A1` holds `content`. */
function a1(content: string) {
  const pkg = open(
    saveXlsx(
      open(
        buildXlsx({ sheets: [{ name: 'S', rows: `<row r="1"><c r="A1">${content}</c></row>` }] })
      )
    )
  );
  const index = workbookIndex(pkg)!;
  const part = xmlPartOf(pkg, sheetByName(index, 'S')!.partName)!;
  const cell = sheetIndex(part).cells.get(cellKey(0, 0))!.el;
  return {
    value: cellValue(pkg, index, cell, sheetStale(index, part.root)),
    shown: wrappedFormula(cell),
  };
}

const EIGHT: ResolvedValue = { value: { kind: 'number', value: 8 }, formula: true, stale: false };

describe('a formula and its value in a processed wrapper (Part 3, 9.2)', () => {
  test('the stored value shows, as for a direct or an alternate formula', () => {
    expect(a1('<f>SUM(B2:B3)</f><v>8</v>').value).toEqual(EIGHT);
    expect(a1(alt('<f>SUM(B2:B3)</f><v>8</v>', '<f>SUM(B2:B3)</f><v>8</v>')).value).toEqual(EIGHT);
    expect(a1(wrap('<f>SUM(B2:B3)</f><v>8</v>')).value).toEqual(EIGHT);
    expect(a1(wrap('<f>SUM(B2:B3)</f><v>8</v>', 'q')).value).toEqual(EIGHT);
    expect(a1(wrap(wrap('<f>SUM(B2:B3)</f><v>8</v>'))).value).toEqual(EIGHT);
    expect(a1(alt(wrap('<f>SUM(B2:B3)</f><v>8</v>'), '')).value).toEqual(EIGHT);
  });

  test('a direct value comes first, and a value never comes from the branch of another formula', () => {
    expect(a1(`${wrap('<f>1</f><v>3</v>')}<v>8</v>`).value).toEqual(EIGHT);
    // The wrapper with the formula has no value; the next one holds a value of its own formula.
    const other = a1(`${wrap('<f>1</f>')}${wrap('<f>2</f><v>8</v>')}`).value;
    const empty: ResolvedValue = { value: { kind: 'empty' }, formula: true, stale: true };
    expect(other).toEqual(empty);
  });

  test('a processed fallback never takes its formula text from a later choice', () => {
    const five = '<f>2+3</f><v>5</v>';
    const other = '<f>40+2</f><v>42</v>';
    for (const body of [wrap(five), wrap(alt(other, five))]) {
      const result = a1(alt(other, body));
      expect(result.value.value).toEqual({ kind: 'number', value: 5 });
      expect(result.shown).toBeUndefined();
    }
  });

  test('the formula bar shows no text from a processed wrapper, and the text of a branch', () => {
    expect(a1(wrap('<f>SUM(B2:B3)</f><v>8</v>')).shown).toBeUndefined();
    const shown = a1(alt('<f>SUM(B2:B3)</f><v>8</v>', '<f>1</f><v>8</v>')).shown;
    expect(shown?.children.map((n) => (n.type === 'text' ? n.value : '')).join('')).toBe('1');
  });
});
