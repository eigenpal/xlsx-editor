// The workbook: `Bank` has the filter `A1:D{last}` (`x:autoFilter/@ref`, `ST_Ref`, ECMA-376 Part 1,
// 18.18.62) with a name in B, an amount in C and a running total in D (`x:f`, `CT_CellFormula`,
// 18.3.1.40). `Report` has the formulas that refuse an insert, and as many rows of numbers.

import { buildXlsx, c, row } from '../../../fixtures/builder.ts';

export type Cells = Readonly<Record<string, string | number>>;

export interface Book {
  /** The last record row. */
  readonly last: number;
  /** The formulas of `Report`. */
  readonly report?: Cells;
  /** Hide the rows of the formulas of `Report` (`x:row/@hidden`, `CT_Row`, 18.3.1.73). */
  readonly reportHidden?: boolean;
  /** Protect `Report`, whose cells are all locked (`x:sheetProtection`, 18.3.1.85). */
  readonly reportLocked?: boolean;
  /** The cells of `Bank` below the filter. A string is a formula. */
  readonly below?: Cells;
  /** The range of the defined name `Amounts` (`CT_DefinedName`, 18.2.5). */
  readonly amounts?: string;
}

const cell = (ref: string, v: string | number) =>
  typeof v === 'string' ? c(ref, 0, { f: v }) : c(ref, v);
const rowsOf = (cells: Cells, attrs = '') =>
  Object.entries(cells)
    .map(([ref, v]) => row(Number(ref.slice(1)), [cell(ref, v)], attrs))
    .join('');
const upTo = (last: number, make: (r: number) => string) =>
  Array.from({ length: last - 1 }, (_, k) => make(k + 2)).join('');

export function book({ last, report = {}, below = {}, amounts, ...more }: Book): Uint8Array {
  const heads = ['Date', 'Payment', 'Amount', 'Balance'];
  return buildXlsx({
    ...(amounts && { definedNames: `<definedName name="Amounts">${amounts}</definedName>` }),
    sheets: [
      {
        name: 'Bank',
        rows:
          row(
            1,
            heads.map((v, k) => c(`${'ABCD'[k]}1`, v))
          ) +
          upTo(last, (r) =>
            row(r, [
              c(`A${r}`, 'Monday'),
              c(`B${r}`, 'Invoice'),
              c(`C${r}`, r * 10),
              c(`D${r}`, 0, { f: `SUM(C$1:C${r})` }),
            ])
          ) +
          rowsOf(below),
        beforeMerges: `<autoFilter ref="A1:D${last}"/>`,
      },
      {
        name: 'Report',
        rows:
          rowsOf(report, more.reportHidden ? 'hidden="1"' : '') +
          upTo(last, (r) => row(r + 20, [c(`H${r + 20}`, r)])),
        ...(more.reportLocked && { beforeMerges: '<sheetProtection sheet="1"/>' }),
      },
    ],
  });
}
