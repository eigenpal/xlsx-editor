/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
// ECMA-376 Part 1, 18.2.28 (x:workbookPr, CT_WorkbookPr), 18.17.4.1,
// 18.17.4.2 and Part 4, 15.3.4. The dates follow the workbook setting.
import type { FixtureSheet } from '../../../../../scripts/fixtures/builder';
import type { TextLocale } from '../../formula-engine/families/text';
import type { Unsupported } from '../../formula/formula-values';
import { c, row, check as calculate, refuse, type Expected } from './writer-functions';
export { error } from './writer-functions';
interface Settings {
  readonly date1904?: boolean;
  readonly locale?: 'point' | 'comma';
}
const comma: TextLocale = {
  decimal: ',',
  group: '.',
  currency: '€',
  currencyAfter: true,
  currencySpace: true,
  negative: 'minus-first',
};
const point: TextLocale = {
  decimal: '.',
  group: ',',
  currency: '$',
  currencyAfter: false,
  currencySpace: false,
  negative: 'parentheses',
};

export const pointRegion = { locale: point, arrayText: { concise: ', ', column: ',', row: ';' } };
// No region is the default, because a writer of a connected workbook has none unless its host
// supplies one. A case that needs a region names it, and its title says so.
function region(settings: Settings) {
  if (settings.locale === undefined) return undefined;
  return settings.locale === 'comma' ? { locale: comma } : pointRegion;
}
// The dates in H1:H4 are 1 to 4 January 2024. The profile follows the x:workbookPr flag.
function inputs(settings: Settings): FixtureSheet {
  const first = settings.date1904 ? 43830 : 45292;
  return {
    name: 'Inputs',
    rows:
      row(1, [
        c('A1', 3),
        c('B1', 4),
        c('C1', -5),
        c('D1', '007'),
        c('E1', 'Ab&<'),
        c('F1', true),
        c('G1', '3+4j'),
        c('H1', first),
        c('I1', 0),
        c('J1', 1),
        c('K1', 0.5),
        c('L1', '101011'),
        c('M1', '2'),
        c('N1', '1,234.50'),
      ]) +
      row(2, [
        c('A2', 6),
        c('B2', 8),
        c('C2', -2),
        c('D2', '-12'),
        c('E2', 'bC'),
        c('F2', false),
        c('G2', '3-4j'),
        c('H2', first + 1),
        c('I2', -1),
        c('J2', 2),
        c('K2', 0.25),
        c('L2', 'FF'),
        c('M2', 'i'),
        c('N2', '1.234,50'),
        c('U2', ''),
      ]) +
      row(3, [
        c('A3', 12),
        c('B3', 5),
        c('C3', -0.125),
        c('D3', 'no'),
        c('E3', 'a|b|c'),
        c('G3', '-j'),
        c('H3', first + 2),
        c('I3', 90),
        c('J3', 10),
        c('L3', '77'),
        c('M3', '0'),
        c('U3', '#DIV/0!', { t: 'e' }),
      ]) +
      row(4, [
        c('A4', 15),
        c('B4', 16),
        c('C4', 1234.5),
        c('D4', '  A  b  '),
        c('E4', 'Ｗ９'),
        c('H4', first + 3),
        c('I4', 180),
        c('J4', 255),
        c('L4', 'XML'),
        c('M4', '1'),
        c('U4', '#N/A', { t: 'e' }),
      ]),
  };
}

export function check(formula: string, value: Expected, settings: Settings = {}, tolerance = 0) {
  calculate(
    formula,
    value,
    [inputs(settings)],
    tolerance,
    region(settings),
    settings.date1904,
    Date.UTC(2024, 1, 29, 18)
  );
}
export function reject(formula: string, reason: Unsupported['reason'], settings: Settings = {}) {
  refuse(formula, reason, [inputs(settings)], region(settings), settings.date1904);
}
