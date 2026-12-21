import { buildXlsx, c, row } from '../../../fixtures/builder.ts';

// A2 stores 41. It is the second result only when the master's x:f/@ref
// covers it (CT_CellFormula, ECMA-376 Part 1, 18.3.1.40). The format list
// holds one custom x:numFmt (CT_NumFmt, 18.8.30) for the preview.
export function book(array: boolean, decimal = 3) {
  return buildXlsx({
    sheets: [
      {
        name: 'Items',
        rows:
          row(1, [
            '<c r="A1"><f t="array" ref="' +
              (array ? 'A1:A2' : 'A1') +
              '">B1' +
              (array ? ':B2' : '') +
              '</f><v>27</v></c>',
            c('B1', 27),
          ]) +
          row(2, [c('A2', 41), c('B2', 41)]) +
          row(3, [c('A3', 27)]),
      },
    ],
    styles: {
      numFmts: [
        '<numFmt numFmtId="170" formatCode="' + (decimal === 3 ? '0.000' : '0.0000') + '"/>',
      ],
    },
  });
}
