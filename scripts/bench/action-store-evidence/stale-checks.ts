// Runtime evidence for the reads behind the mark of a stale cell: the array ranges that meet the
// window (`store/cells.ts#arrayFormulaBounds`) and the shown stale cells
// (`editor/stale-cells.ts#staleWindow`). Each site has a positive check and a control with
// another outcome.
//
// The content, by ECMA-376 Part 1: an array formula `x:f/@t="array"` whose output cells in
// `x:f/@ref` hold no `x:f` (18.3.1.40, `CT_CellFormula`), and `x:calcPr/@fullCalcOnLoad`, which
// asks for a calculation (18.2.2, `CT_CalcPr`).

import { c, row, type FixtureWorkbook } from '../../fixtures/builder.ts';
import { staleWindow } from '../../../packages/core/src/editor/stale-cells.ts';
import { PRINT_PROFILE } from '../../../packages/core/src/layout/metrics.ts';
import { layoutSheet } from '../../../packages/core/src/layout/sheet-layout.ts';
import type { XlsxPackage } from '../../../packages/core/src/store/package/package.ts';
import {
  arrayFormulaBounds,
  type CellBounds,
} from '../../../packages/core/src/store/store/cells.ts';
import { consumerId, sheet, sheetXml, type StoreCase } from './kit.ts';
import { FIXED_MEASURER } from './layout-checks.ts';

const BOUNDS_IDS = ['store.arrayRangesOf', 'store.sheetIndex'].map((reader) =>
  consumerId('store/store/cells.ts', 'arrayFormulaBounds', reader, 1)
);
const WINDOW_ID = consumerId('editor/stale-cells.ts', 'staleWindow', 'store.workbookIndex', 1);
const CELL_IDS = ['staleWindow', 'storesNoResult'].map((site) =>
  consumerId('editor/stale-cells.ts', site, 'store.sheetIndex', 1)
);

/** The consumer IDs of the mark, each with the calls that every record must show. */
export const STALE_CONSUMERS: Readonly<Record<string, readonly string[]>> = Object.fromEntries([
  ...BOUNDS_IDS.map((id) => [id, ['arrayFormulaBounds', 'arrayRangesBuilds']]),
  [WINDOW_ID, ['staleWindow']],
  ...CELL_IDS.map((id) => [id, ['staleWindow']]),
]);

/** An input A1, an array formula in B1 with the output B2, and a formula in C1. */
const book = (stale: boolean): FixtureWorkbook => ({
  ...(stale ? { calcPr: 'fullCalcOnLoad="1"' } : {}),
  sheets: [
    sheet(
      'S',
      '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="array" ref="B1:B2">A1:A2*2</f><v>2</v></c>' +
        '<c r="C1"><f>A1*3</f><v>3</v></c></row>' +
        row(2, [c('A2', 2), c('B2', 4)])
    ),
  ],
});

/** A formula in A1 with the stored value `value` (`x:v`, 18.3.1.96), and two with a result. */
const single = (value: string): FixtureWorkbook => ({
  calcPr: 'fullCalcOnLoad="1"',
  sheets: [
    sheet(
      'S',
      '<row r="1"><c r="A1"><f>1+1</f>' +
        value +
        '</c><c r="B1" t="str"><f>""</f><v></v></c>' +
        '<c r="C1"><f>1+2</f><v>3</v></c></row>'
    ),
  ],
});

const boundsOf =
  (area: CellBounds): StoreCase['run'] =>
  ([pkg], call) =>
    call('arrayFormulaBounds', arrayFormulaBounds)(sheetXml(pkg!), area);

/**
 * The first cell of each marked range in a window of 400 by 100 points at the top left, with `*`
 * after a cell that stores no result.
 */
const markedCells: StoreCase['run'] = ([pkg], call) =>
  call('staleWindow', (p: XlsxPackage, name: string, width: number, height: number) => {
    const view = { width, height, scrollX: 0, scrollY: 0 };
    const options = { measurer: FIXED_MEASURER, profile: PRINT_PROFILE };
    return staleWindow(p, layoutSheet(p, name, view, options)!).stale.map(
      ({ start, noResult }) => `${start.row},${start.col}${noResult ? '*' : ''}`
    );
  })(pkg!, 'S', 400, 100);

export const STALE_CASES: readonly StoreCase[] = [
  {
    check: 'store.cells.array-formula-bounds.meets',
    ids: BOUNDS_IDS,
    books: [book(true)],
    // One build reads the 5 cells of the sheet once.
    expected: {
      result: [{ firstRow: 0, firstCol: 1, lastRow: 1, lastCol: 1 }],
      work: { arrayRangesBuilds: 1, arrayRangesVisits: 5 },
    },
    run: boundsOf({ firstRow: 1, firstCol: 0, lastRow: 9, lastCol: 9 }),
  },
  {
    check: 'store.cells.array-formula-bounds.outside',
    ids: BOUNDS_IDS,
    books: [book(true)],
    expected: { result: [], work: { arrayRangesBuilds: 1, arrayRangesVisits: 5 } },
    run: boundsOf({ firstRow: 2, firstCol: 0, lastRow: 9, lastCol: 9 }),
  },
  {
    check: 'editor.stale-window.flagged',
    ids: [WINDOW_ID],
    books: [book(true)],
    expected: {
      result: ['0,1', '0,2', '1,1'],
      work: { sheetIndexBuilds: 1, arrayRangesBuilds: 1 },
    },
    run: markedCells,
  },
  {
    // Only the formula with no stored value has no result.
    check: 'editor.stale-window.no-result',
    ids: CELL_IDS,
    books: [single('')],
    expected: { result: ['0,0*', '0,1', '0,2'], work: { sheetIndexBuilds: 1 } },
    run: markedCells,
  },
  {
    // A stored value that cannot be read shows no text too, and it is a stored result.
    check: 'editor.stale-window.unreadable',
    ids: CELL_IDS,
    books: [single('<v>x</v>')],
    expected: { result: ['0,0', '0,1', '0,2'], work: { sheetIndexBuilds: 1 } },
    run: markedCells,
  },
  {
    // A workbook with no flag marks nothing, and reads no array range.
    check: 'editor.stale-window.current',
    ids: [WINDOW_ID],
    books: [book(false)],
    expected: { result: [], work: { sheetIndexBuilds: 1, arrayRangesBuilds: 0 } },
    run: markedCells,
  },
];
