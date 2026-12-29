// The cases of the confirmed cells of a connected workbook (`index.ts`). Each case gives the
// question, the answer that the workbook below determines, and the reads that the answer needs.
// The answers and the reads are written by hand from the workbook, never from a run.
//
// ECMA-376 Part 1: `x:c` (`CT_Cell`, 18.3.1.4), `x:c/@t` (`ST_CellType`, 18.18.11), `x:f`
// (`CT_CellFormula`, 18.3.1.40), `x:row` (`CT_Row`, 18.3.1.73) and `x:r` (`CT_RElt`, 18.4.4).

import { buildXlsx, c, row } from '../../../fixtures/builder.ts';
import type { CellInput, WorkbookOp } from '../../../../packages/core/src/store/index.ts';

/**
 * `Items` has cells in rows 1, 3, 40 and 1048576 only. H1 and C40 have a format and no content.
 * `Other` has other content at the same addresses, so a read of the wrong sheet shows.
 */
export const bytes = buildXlsx({
  strings: ['Oats'],
  rawStrings: ['<si><r><t>Oa</t></r><r><rPr><b/></rPr><t>ts</t></r></si>'],
  styles: { cellXfs: ['<xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0"/>'] },
  sheets: [
    {
      name: 'Items',
      rows: [
        row(1, [
          c('A1', 12),
          c('B1', 0, { t: 's' }),
          c('C1', true),
          c('D1', '2026-12-23', { t: 'd' }),
          c('E1', 60, { f: 'A1*5' }),
          c('F1', 1, { t: 's' }),
          c('G1', '12'),
          c('H1', undefined, { s: 1 }),
        ]),
        row(3, ['<c r="A3"><f t="shared" ref="A3:B3" si="0">A1+1</f><v>13</v></c>']),
        row(40, [c('A40', 6), c('B40', 7), c('C40', undefined, { s: 1 }), c('D40', 8)]),
        row(1048576, [c('XFD1048576', 9)]),
      ].join(''),
    },
    { name: 'Other', rows: row(1, [c('A1', 5)]) + row(40, [c('C40', 4)]) },
  ],
});

/** What a run observed. */
export interface Outcome {
  /** One answer for each `holds` question, or the cells that `filled` gave. */
  readonly answer: readonly (boolean | string)[];
  /** The cell lookups by address, in order, such as `Items!A1`. */
  readonly lookups: readonly string[];
  /** The rows whose cells were read, in order and each once, such as `Items!40`. */
  readonly rows: readonly string[];
}

export type Question =
  | {
      readonly kind: 'holds';
      readonly sheet: string;
      readonly cells: readonly (readonly [ref: string, input: CellInput])[];
    }
  | { readonly kind: 'filled'; readonly sheet: string; readonly ref: string };

export interface CellCase {
  readonly check: string;
  /** Whether the workbook has the sheet. Without it, no worksheet index is read. */
  readonly known: boolean;
  /** An edit through the store before the question: the index then comes from the edit. */
  readonly edit?: readonly WorkbookOp[];
  readonly ask: Question;
  readonly want: Outcome;
}

const number = (value: number): CellInput => ({ type: 'number', value });
const text = (value: string): CellInput => ({ type: 'string', value });
const formula = (value: string): CellInput => ({ type: 'formula', text: value });
const EMPTY: CellInput = { type: 'empty' };
const NOTHING: Outcome = { answer: [], lookups: [], rows: [] };

export const CASES: readonly CellCase[] = [
  {
    check: 'confirmed-cells.holds.equal',
    known: true,
    ask: {
      kind: 'holds',
      sheet: 'Items',
      cells: [
        ['A1', number(12)],
        ['B1', text('Oats')],
        ['C1', { type: 'boolean', value: true }],
        ['D1', { type: 'date', iso: '2026-12-23' }],
        ['E1', formula('A1*5')],
        ['XFD1048576', number(9)],
      ],
    },
    want: {
      answer: [true, true, true, true, true, true],
      lookups: ['Items!A1', 'Items!B1', 'Items!C1', 'Items!D1', 'Items!E1', 'Items!XFD1048576'],
      rows: ['Items!1', 'Items!1048576'],
    },
  },
  {
    check: 'confirmed-cells.holds.other-value',
    known: true,
    ask: {
      kind: 'holds',
      sheet: 'Items',
      cells: [
        ['A1', number(13)],
        ['B1', text('oats')],
        ['C1', { type: 'boolean', value: false }],
        ['D1', { type: 'date', iso: '2026-12-24' }],
        ['E1', formula('A1*6')],
      ],
    },
    want: {
      answer: [false, false, false, false, false],
      lookups: ['Items!A1', 'Items!B1', 'Items!C1', 'Items!D1', 'Items!E1'],
      rows: ['Items!1'],
    },
  },
  {
    // The text of a number, the result of a formula, rich text with the same characters, and a
    // shared formula with the same text are each more or less than the entered value.
    check: 'confirmed-cells.holds.other-kind',
    known: true,
    ask: {
      kind: 'holds',
      sheet: 'Items',
      cells: [
        ['G1', number(12)],
        ['A1', text('12')],
        ['E1', number(60)],
        ['F1', text('Oats')],
        ['A3', formula('A1+1')],
      ],
    },
    want: {
      answer: [false, false, false, false, false],
      lookups: ['Items!G1', 'Items!A1', 'Items!E1', 'Items!F1', 'Items!A3'],
      rows: ['Items!1', 'Items!3'],
    },
  },
  {
    // A clear is complete in an absent cell and in a cell with only a format. An absent cell
    // holds no entered value.
    check: 'confirmed-cells.holds.empty',
    known: true,
    ask: {
      kind: 'holds',
      sheet: 'Items',
      cells: [
        ['Z99', EMPTY],
        ['H1', EMPTY],
        ['A1', EMPTY],
        ['E1', EMPTY],
        ['Z99', number(0)],
      ],
    },
    want: {
      answer: [true, true, false, false, false],
      lookups: ['Items!Z99', 'Items!H1', 'Items!A1', 'Items!E1', 'Items!Z99'],
      rows: ['Items!1'],
    },
  },
  {
    // The same address on another sheet. Sheet names compare without case.
    check: 'confirmed-cells.holds.second-sheet',
    known: true,
    ask: {
      kind: 'holds',
      sheet: 'OTHER',
      cells: [
        ['A1', number(5)],
        ['A1', number(12)],
      ],
    },
    want: { answer: [true, false], lookups: ['Other!A1', 'Other!A1'], rows: ['Other!1'] },
  },
  {
    // A clear on a sheet that does not exist is not complete either.
    check: 'confirmed-cells.holds.unknown-sheet',
    known: false,
    ask: {
      kind: 'holds',
      sheet: 'Missing',
      cells: [
        ['A1', number(12)],
        ['Z99', EMPTY],
      ],
    },
    want: { ...NOTHING, answer: [false, false] },
  },
  {
    check: 'confirmed-cells.holds.after-edit',
    known: true,
    edit: [{ op: 'setCellValue', sheet: 'Items', ref: 'A1', value: number(13) }],
    ask: {
      kind: 'holds',
      sheet: 'Items',
      cells: [
        ['A1', number(13)],
        ['A1', number(12)],
      ],
    },
    want: { answer: [true, false], lookups: ['Items!A1', 'Items!A1'], rows: ['Items!1'] },
  },
  {
    // Only the cells inside the range count. A40 and D40 are beside it, and C40 has no content.
    check: 'confirmed-cells.filled.block',
    known: true,
    ask: { kind: 'filled', sheet: 'Items', ref: 'B2:C41' },
    want: { answer: ['B40'], lookups: [], rows: ['Items!3', 'Items!40'] },
  },
  {
    // The range names each cell of the grid. The walk reads the four rows that exist.
    check: 'confirmed-cells.filled.whole-sheet',
    known: true,
    ask: { kind: 'filled', sheet: 'Items', ref: 'A1:XFD1048576' },
    want: {
      answer: [
        ...['A1', 'B1', 'C1', 'D1', 'E1', 'F1', 'G1', 'A3', 'A40', 'B40', 'D40', 'XFD1048576'],
      ],
      lookups: [],
      rows: ['Items!1', 'Items!3', 'Items!40', 'Items!1048576'],
    },
  },
  {
    check: 'confirmed-cells.filled.gap',
    known: true,
    ask: { kind: 'filled', sheet: 'Items', ref: 'A41:XFD1048575' },
    want: NOTHING,
  },
  {
    check: 'confirmed-cells.filled.second-sheet',
    known: true,
    ask: { kind: 'filled', sheet: 'OTHER', ref: 'B2:C41' },
    want: { answer: ['C40'], lookups: [], rows: ['Other!40'] },
  },
  {
    check: 'confirmed-cells.filled.unknown-sheet',
    known: false,
    ask: { kind: 'filled', sheet: 'Missing', ref: 'A1:XFD1048576' },
    want: NOTHING,
  },
  {
    check: 'confirmed-cells.filled.after-edit',
    known: true,
    edit: [
      { op: 'clearValues', sheet: 'Items', ref: 'B40' },
      { op: 'setCellValue', sheet: 'Items', ref: 'C20', value: number(1) },
    ],
    ask: { kind: 'filled', sheet: 'Items', ref: 'B2:C41' },
    want: { answer: ['C20'], lookups: [], rows: ['Items!3', 'Items!20', 'Items!40'] },
  },
];
