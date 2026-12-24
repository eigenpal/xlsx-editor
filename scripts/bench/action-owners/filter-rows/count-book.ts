// The workbook for the count of a new row: `Bank` has the filter `A1:D{last}` (`x:autoFilter/@ref`,
// `ST_Ref`, ECMA-376 Part 1, 18.18.62) with a day in A, a name in B, an amount in C and a total of
// some records in D (`x:f`, `CT_CellFormula`, 18.3.1.40). The first day has the rows 2 and 3, and the
// second day has the others. `Report` adds the totals, and holds as many rows of numbers.

import { buildXlsx, c, row } from '../../../fixtures/builder.ts';
import type { Cells } from './book.ts';

export interface CountBook {
  /** The last record row. */
  readonly last: number;
  /** The formulas and typed totals in D. */
  readonly totals: Cells;
  /** The formulas of `Report`. */
  readonly report?: Cells;
  /** The keys of the two days. A number is a date serial. */
  readonly days?: readonly [string | number, string | number];
  /** The content of the defined name `Rate` (`CT_DefinedName`, 18.2.5). */
  readonly rate?: string;
}

const cell = (ref: string, v: string | number) =>
  typeof v === 'string' ? c(ref, 0, { f: v }) : c(ref, v);

/** The rows `first` to `end`: the cells of `own`, and then the cell of `cells` in the column `col`. */
function rowsOf(
  first: number,
  end: number,
  own: (r: number) => string[],
  col: string,
  cells: Cells
) {
  let xml = '';
  for (let r = first; r <= end; r += 1) {
    const more = cells[`${col}${r}`];
    const list = [...own(r), ...(more === undefined ? [] : [cell(`${col}${r}`, more)])];
    if (list.length > 0) xml += row(r, list);
  }
  return xml;
}

export const DAYS = ['2026-12-01', '2026-12-02'] as const;

export function countBook({ last, totals, report = {}, days = DAYS, rate }: CountBook) {
  const heads = ['Date', 'Payment', 'Amount', 'Day total'];
  return buildXlsx({
    ...(rate !== undefined && {
      definedNames: `<definedName name="Rate">${rate}</definedName>`,
    }),
    sheets: [
      {
        name: 'Bank',
        rows:
          row(
            1,
            heads.map((v, k) => c(`${'ABCD'[k]}1`, v))
          ) +
          rowsOf(
            2,
            last,
            (r) => [c(`A${r}`, days[r <= 3 ? 0 : 1]), c(`C${r}`, r * 10)],
            'D',
            totals
          ),
        beforeMerges: `<autoFilter ref="A1:D${last}"/>`,
      },
      {
        name: 'Report',
        rows:
          rowsOf(2, 9, () => [], 'B', report) +
          rowsOf(21, last + 19, (r) => [c(`H${r}`, r)], 'B', {}),
      },
    ],
  });
}
