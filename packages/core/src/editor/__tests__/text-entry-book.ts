// The synthetic list of the text entry tests: a workbook, and the place of a reference in it.

import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';

const DATE = 1;
const AMOUNT = 2;
const TEXT = 3;
/** Rows 2 and 3 of a list: a date (A), an amount (B), text (C, `@`), a General number (D), a note (E). */
export const book = () =>
  buildXlsx({
    sheets: [
      {
        name: 'Log',
        rows:
          row(1, [
            c('A1', 'Date'),
            c('B1', 'Net'),
            c('C1', 'Code'),
            c('D1', 'Kg'),
            c('E1', 'Note'),
          ]) +
          row(2, [
            c('A2', 46338, { s: DATE }),
            c('B2', 840.5, { s: AMOUNT }),
            c('C2', 'A-1', { s: TEXT }),
            c('D2', 3.5),
            c('E2', 'fine'),
          ]) +
          row(3, [
            c('A3', undefined, { s: DATE }),
            c('B3', undefined, { s: AMOUNT }),
            c('C3', undefined, { s: TEXT }),
          ]) +
          row(4, [c('A4', undefined, { s: DATE }), c('B4', undefined, { s: AMOUNT })]),
      },
      { name: 'Other', rows: row(1, [c('A1', 1)]) },
    ],
    styles: {
      numFmts: [
        '<numFmt numFmtId="164" formatCode="dd/mm/yyyy"/>',
        '<numFmt numFmtId="165" formatCode="#,##0.00"/>',
      ],
      cellXfs: [164, 165, 49].map(
        (id) =>
          `<xf numFmtId="${id}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`
      ),
    },
  });

export const at = (ref: string) => ({ row: Number(ref.slice(1)) - 1, col: ref.charCodeAt(0) - 65 });
