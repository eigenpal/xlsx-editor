/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// TEXT (ECMA-376 Part 1, 18.17.7.322) against the committed text of the reference PDFs: each
// number format case (x:numFmt, CT_NumFmt, 18.8.30) of `scripts/fixtures/cases.ts`, in the number
// locale of the reference (`fixtures/references.json`), and its text in `fixtures/measured.json`.
// Also the records of `fixtures/calculated.json` that the text and calendar families cite.
import { describe, expect, test } from 'bun:test';
import calculated from '../../../../../../../fixtures/calculated.json';
import { referenceLocale } from '../../../../../../../scripts/fidelity/references';
import {
  caseCell,
  FORMAT_CASES,
  FORMAT_CASES_1904,
  FORMAT_CASES_MORE,
  type FormatCase,
} from '../../../../../../../scripts/fixtures/cases';
import { measuredCells } from '../../../../../../../scripts/fixtures/measured';
import type { DateSystem } from '../index';
import { DOT, evalText } from './text-eval';

/** Codes of built-in formats (18.8.30). The reference locale replaces some, such as 20 to 22. */
const BUILT_IN: Readonly<Record<number, string>> = {
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  45: 'mm:ss',
};

/** Each case that TEXT calculates, as "value code", with its text checked. */
function agreed(fixture: string, cases: readonly FormatCase[], dateSystem: DateSystem): string[] {
  const reference = referenceLocale(fixture)!;
  const locale = { ...DOT, decimal: reference.decimal, group: reference.group };
  const shown = measuredCells(fixture);
  const out: string[] = [];
  cases.forEach((k, i) => {
    const code = k.code ?? reference.builtins?.[k.id!] ?? BUILT_IN[k.id!];
    if (code === undefined || k.isoDate) return;
    const { value } = evalText('TEXT(A1,B1)', {
      cells: { A1: k.value, B1: code },
      options: { locale, dateSystem },
    });
    if (value === 'function-not-calculated TEXT') return;
    const id = `${k.value} ${code}`;
    expect([id, value]).toEqual([id, `"${shown[caseCell(i).ref]!.text}"`]);
    out.push(id);
  });
  return out;
}

describe('TEXT and the text of the reference PDFs', () => {
  test('the 1900 date system', () => {
    expect(agreed('number-formats', FORMAT_CASES, '1900')).toEqual([
      '2.5 0',
      '-2.5 0',
      '3.14159 0.00',
      '1234567 #,##0',
      '1234.5 #,##0.00',
      '-1234.5 #,##0.00',
      '0.256 0%',
      '0.25678 0.00%',
      '12345 0.00E+00',
      '45352 dd/mm/yyyy',
      '0.75 hh:mm',
      '0.5004 hh:mm:ss',
      '45352.75 dd/mm/yyyy hh:mm',
      '-1234 #,##0;-#,##0',
      '-1234.5 #,##0.00;-#,##0.00',
      '0.0123 mm:ss',
      '3.14159 0.000',
      '2.25 0.0',
      '1.5 0.##',
      '2 0.##',
      '0 #',
      '42 00000',
      '1234567 #,##0,',
      '1234567 0.0,,"M"',
      '1234.5 "$"#,##0',
      '5 \\$0',
      '0.256 0%',
      '12345 0.00E+00',
      '0 0;-0;"zero";"text:"@',
      '-5 0;-0;"zero";"text:"@',
      'abc 0;-0;"zero";"text:"@',
      '45352 yyyy-mm-dd',
      '0.999999 h:mm:ss',
      '61 yyyy-mm-dd hh:mm',
    ]);
    expect(agreed('number-formats-more', FORMAT_CASES_MORE, '1900')).toEqual([
      '0.3 hh:mm',
      '0.3 hh:mm:ss',
      '45352.3 dd/mm/yyyy hh:mm',
      '1234 #,##0;-#,##0',
      '1234 #,##0;[Red]-#,##0',
      '1234.5 #,##0.00;-#,##0.00',
      '1234.5 #,##0.00;[Red]-#,##0.00',
    ]);
  });

  test('the 1904 date system', () => {
    expect(agreed('dates-1904', FORMAT_CASES_1904, '1904')).toEqual([
      '0 dd/mm/yyyy',
      '1 dd/mm/yyyy',
      '1 yyyy-mm-dd',
      '45000 yyyy-mm-dd',
      '1.5 yyyy-mm-dd hh:mm',
    ]);
  });
});

test('the calculated records that the families cite hold the cited values', () => {
  const sheets = calculated.fixtures['formula-calc'].cells as unknown as Record<
    string,
    Record<string, { readonly v: string }>
  >;
  const cited = [
    // A fraction of a count, a position or a place drops toward zero, after the bound check.
    ['LeftFraction', 'A1', 'a'],
    ['MidFraction', 'A1', 'bc'],
    ['RoundFraction', 'A1', '1.3'],
    ['LeftNegativeFraction', 'A1', '#VALUE!'],
    ['Functions', 'C27', '#VALUE!'],
    // A written empty optional argument is 0 or FALSE, not the omitted argument.
    ['VlookupEmptyFlag', 'G1', '20'],
    ['VlookupEmptyFlagBetween', 'G1', '#N/A'],
    ['MatchEmptyType', 'A1', '#N/A'],
    // A tilde before another character is itself, and two texts compare without case.
    ['MatchTildePlain', 'G1', '1'],
    ['MatchTildeEnd', 'G1', '1'],
    ['TextEqualCase', 'A1', '1'],
    // TRUE is 1 and an empty value is 0 in a number context.
    ['TruePlusOne', 'A1', '2'],
    ['EmptyCompare', 'B1', '1'],
  ] as const;
  for (const [sheet, cell, value] of cited)
    expect([sheet, sheets[sheet]?.[cell]?.v]).toEqual([sheet, value]);
});
