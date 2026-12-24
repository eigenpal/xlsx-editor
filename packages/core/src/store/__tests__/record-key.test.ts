// A payment key must have a value in the grid. See x:c (CT_Cell, ECMA-376 Part 1,
// 18.3.1.4), x:v (ST_Xstring, 18.3.1.96) and x:si (CT_Rst, 18.4.8).
import { describe, expect, test } from 'bun:test';
import { buildXlsx, row } from '../../../../../scripts/fixtures/builder.ts';
import { cellValue } from '../../cascade/values.ts';
import { readXlsx, workbookIndex, xmlPartOf } from '../index.ts';
import { plainKey, typedKey } from '../structure/typed-keys.ts';
import { sheetIndex } from '../workbook/sheet-index.ts';

function read(type: string, value: string) {
  const cell = `<c r="A1" t="${type}"><v>${value}</v></c>`;
  const result = readXlsx(
    buildXlsx({
      sheets: [{ name: 'Payments', rows: row(1, [cell]) }],
      strings: ['Water', 'Flour'],
    })
  );
  if (!result.ok) throw new Error('Cannot open payment test');
  const { pkg } = result;
  const index = workbookIndex(pkg)!;
  const [entry] = sheetIndex(xmlPartOf(pkg, index.sheets[0]!.partName)!).cells.values();
  const shown = cellValue(pkg, index, entry!.el, false).value;
  return [shown.kind, plainKey(pkg, entry!), typedKey(pkg, entry!)];
}

describe('payment keys use the same values as the grid', () => {
  test('a valid serial, decimal or shared string still identifies a record', () => {
    expect(read('n', '46356')).toEqual(['number', 46356, 46356]);
    expect(read('n', '-2.75e+1')).toEqual(['number', -27.5, -27.5]);
    expect(read('s', '01')).toEqual(['string', 'Flour', 'Flour']);
    expect(read('s', '0')).toEqual(['string', 'Water', 'Water']);
  });

  test('an invalid shared string index cannot identify another account', () => {
    for (const value of ['0x1', '1.0', ' 1', '1 ', '+1', '-0', '0000000001', '1e0', '2', '']) {
      expect(read('s', value)).toEqual(['empty', undefined, undefined]);
    }
  });

  test('a blank or invalid number cannot identify a payment day', () => {
    for (const value of ['0x10', ' 10', '3 ', '0b10', '1e400', ' ', '', '0'.repeat(65)]) {
      expect(read('n', value)).toEqual(['empty', undefined, undefined]);
    }
  });
});
