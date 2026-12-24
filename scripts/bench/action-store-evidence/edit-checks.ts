// Runtime evidence for the store reads of a cell write and of a structural edit, through the one
// entry of every typed op (`applyOps` in `store/store/ops.ts`): the reads of `applyOp` for a value
// write, the formula flag of `applyOps`, the unsharing of a shared formula
// (`store/store/shared-formulas.ts#unshareChildren`), and the move of the cells of each worksheet
// (`store/structure/sheet-cells.ts#moveSheetCells`). Each site has a positive check and a fault
// control with another outcome. A result names cells by their reference, read from the XML of
// the result, never from a cache of the store.
//
// The content, by ECMA-376 Part 1: a shared formula master `x:f/@t="shared"` with `@ref` and its
// children with the same `@si` (18.3.1.40, `CT_CellFormula`); a row format `x:row/@s` with
// `@customFormat` (18.3.1.73, `CT_Row`) that a new cell of the row takes, as an index into
// `x:cellXfs` (18.8.10, `CT_CellXfs`); and `x:calcPr/@fullCalcOnLoad` (18.2.2, `CT_CalcPr`).

import type { FixtureWorkbook } from '../../fixtures/builder.ts';
import type { XlsxPackage } from '../../../packages/core/src/store/package/package.ts';
import { attr, child, children, textOf } from '../../../packages/core/src/store/package/query.ts';
import { applyOps, type HistoryOp } from '../../../packages/core/src/store/store/ops.ts';
import { consumerId, firstSheet, sheet, type StoreCase } from './kit.ts';

const OPS = 'store/store/ops.ts';
const APPLY_OP_PRESENT = consumerId(OPS, 'applyOp', 'store.sheetIndex', 1);
const APPLY_OP_MASTER = consumerId(OPS, 'applyOp', 'store.sheetIndex', 2);
const APPLY_OP_FORMAT = consumerId(OPS, 'applyOp', 'store.sheetIndex', 3);
const APPLY_OP_STYLES = consumerId(OPS, 'applyOp', 'store.styleLists', 1);
const APPLY_OPS_INDEX = consumerId(OPS, 'applyOps', 'store.sheetIndex', 1);
const APPLY_OPS_STYLES = consumerId(OPS, 'applyOps', 'store.styleLists', 1);
const APPLY_OPS_BOOK = consumerId(OPS, 'applyOps', 'store.workbookIndex', 1);
const UNSHARE_MASTERS = consumerId(
  'store/store/shared-formulas.ts',
  'unshareChildren',
  'store.sheetIndex',
  1
);
const UNSHARE_CELLS = consumerId(
  'store/store/shared-formulas.ts',
  'unshareChildren',
  'store.sheetIndex',
  2
);
const MOVE_CELLS = consumerId(
  'store/structure/sheet-cells.ts',
  'moveSheetCells',
  'store.sheetIndex',
  1
);
const MOVE_ROWS = consumerId(
  'store/structure/sheet-cells.ts',
  'moveSheetCells',
  'store.sheetIndex',
  2
);

const RECORDS = 'store/structure/filter-records.ts';
const RECORD_EDIT = consumerId(RECORDS, 'filterRecordEdit', 'store.sheetIndex', 1);
const NEW_RECORD = consumerId(RECORDS, 'withNewRecord', 'store.sheetIndex', 1);

const VALUE_CALLS = ['applyOps', 'sheetIndexBuilds'];

/** The consumer IDs of the edits, each with the calls that every record must show. */
export const EDIT_CONSUMERS: Readonly<Record<string, readonly string[]>> = {
  [APPLY_OP_PRESENT]: VALUE_CALLS,
  [APPLY_OP_MASTER]: VALUE_CALLS,
  [APPLY_OP_FORMAT]: VALUE_CALLS,
  [APPLY_OP_STYLES]: VALUE_CALLS,
  [APPLY_OPS_INDEX]: VALUE_CALLS,
  [APPLY_OPS_STYLES]: VALUE_CALLS,
  [APPLY_OPS_BOOK]: VALUE_CALLS,
  [UNSHARE_MASTERS]: VALUE_CALLS,
  [UNSHARE_CELLS]: VALUE_CALLS,
  [MOVE_CELLS]: VALUE_CALLS,
  [MOVE_ROWS]: VALUE_CALLS,
  [RECORD_EDIT]: VALUE_CALLS,
  [NEW_RECORD]: VALUE_CALLS,
};

/**
 * A shared formula over A1:A3 with its master in A1, and row 2 with a row format of index 1.
 * With `farRef`, the formula names the last row of the grid, so a child one row down moves out
 * of it.
 */
const editBook = (farRef: boolean): FixtureWorkbook => ({
  sheets: [
    sheet(
      'S',
      `<row r="1"><c r="A1"><f t="shared" si="0" ref="A1:A3">${farRef ? 'B1048576' : 'B1+1'}</f><v>2</v></c><c r="B1"><v>1</v></c></row>` +
        `<row r="2" s="1" customFormat="1"><c r="A2"><f t="shared" si="0"/><v>3</v></c><c r="B2"><v>2</v></c></row>` +
        `<row r="3"><c r="A3"><f t="shared" si="0"/><v>4</v></c><c r="B3"><v>3</v></c></row>`
    ),
  ],
  styles: { cellXfs: ['<xf numFmtId="2" fontId="0" fillId="0" borderId="0" xfId="0"/>'] },
});

/**
 * A sheet filter over A1:A4 (`x:autoFilter`, 18.3.1.2, `CT_AutoFilter`). The record A3 is hidden,
 * and only the record A2 has a cell format.
 */
const filterBook: FixtureWorkbook = {
  ...editBook(false),
  sheets: [
    {
      ...sheet(
        'S',
        '<row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2" s="1"><v>2</v></c></row>' +
          '<row r="3" hidden="1"><c r="A3"><v>3</v></c></row><row r="4"><c r="A4"><v>4</v></c></row>'
      ),
      beforeMerges: '<autoFilter ref="A1:A4"/>',
    },
  ],
};
const FILTER_WORK = { sheetIndexBuilds: 1, structureSheetVisits: 1 };

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

/** `editBook` with B3 holding its formula only in a choice of `mc:AlternateContent`. */
const wrappedBook: FixtureWorkbook = {
  ...editBook(false),
  sheets: [
    sheet(
      'S',
      '<row r="1"><c r="A1"><v>1</v></c></row>' +
        `<row r="3"><c r="B3"><mc:AlternateContent xmlns:mc="${MC}" xmlns:x14="urn:example:x14">` +
        '<mc:Choice Requires="x14"><f>1+1</f></mc:Choice></mc:AlternateContent></c></row>'
    ),
  ],
};

/** `editBook` with `x:calcPr/@fullCalcOnLoad` set already. */
const flaggedBook: FixtureWorkbook = {
  ...editBook(false),
  calcPr: 'calcId="191029" fullCalcOnLoad="1"',
};

/** Each cell of the first sheet as its reference, format, formula and value, from the XML. */
export function cellsOf(pkg: XlsxPackage, of: XlsxPackage): string[] {
  const part = pkg.parts.get(firstSheet(of));
  if (part?.kind !== 'xml') throw new Error('the edited sheet is not XML');
  const out: string[] = [];
  for (const r of children(child(part.xml.root, 'x:sheetData'), 'x:row'))
    for (const c of children(r, 'x:c')) {
      const f = child(c, 'x:f');
      const formula = f ? `${attr(f, 't') ?? ''}:${attr(f, 'si') ?? ''}:${textOf(f)}` : '';
      out.push(`${attr(c, 'r')}|${attr(c, 's') ?? ''}|${formula}|${textOf(child(c, 'x:v'))}`);
    }
  return out;
}

/** The result of `applyOps`: refused with its code, or the cells, the undo ops and the effects. */
function applied(pkg: XlsxPackage, r: ReturnType<typeof applyOps>): unknown {
  if (!r.ok) return { refused: r.rejection.code };
  return {
    cells: cellsOf(r.pkg, pkg),
    inverse: r.inverse.length,
    effects: r.effects.map((e) => e.op),
  };
}

const run =
  (ops: readonly HistoryOp[]): StoreCase['run'] =>
  ([pkg], call) =>
    applied(pkg!, call('applyOps', applyOps)(pkg!, ops));

const number = (ref: string, value: number): HistoryOp => ({
  op: 'setCellValue',
  sheet: 'S',
  ref,
  value: { type: 'number', value },
});

const VALUE_IDS = [
  APPLY_OP_PRESENT,
  APPLY_OP_MASTER,
  APPLY_OP_FORMAT,
  APPLY_OP_STYLES,
  APPLY_OPS_INDEX,
  APPLY_OPS_STYLES,
  APPLY_OPS_BOOK,
];

export const EDIT_CASES: readonly StoreCase[] = [
  {
    // A new cell in row 2 takes the row format; the book has formulas, so the flag is set.
    check: 'store.edit.value.row-format',
    ids: VALUE_IDS,
    books: [editBook(false)],
    expected: {
      result: {
        cells: [
          'A1||shared:0:B1+1|2',
          'B1|||1',
          'A2||shared:0:|3',
          'B2|||2',
          'C2|1||7',
          'A3||shared:0:|4',
          'B3|||3',
        ],
        inverse: 1,
        effects: ['setFullCalcOnLoad'],
      },
      work: { sheetIndexBuilds: 1, workbookFormulaChecks: 1, formulaScans: 1, sheetIndexDeltas: 1 },
    },
    run: run([number('C2', 7)]),
  },
  {
    // The value replaces the shared master: each child gets its own formula first.
    check: 'store.edit.value.shared-master',
    ids: [...VALUE_IDS, UNSHARE_MASTERS, UNSHARE_CELLS],
    books: [editBook(false)],
    expected: {
      result: {
        cells: ['A1|||7', 'B1|||1', 'A2||::B2+1|3', 'B2|||2', 'A3||::B3+1|4', 'B3|||3'],
        inverse: 3,
        effects: ['setFullCalcOnLoad'],
      },
      work: { sheetIndexBuilds: 2, workbookFormulaChecks: 1, formulaScans: 1, sheetIndexDeltas: 1 },
    },
    run: run([number('A1', 7)]),
  },
  {
    // A child would move out of the grid, so the unsharing refuses the write.
    check: 'store.edit.value.child-leaves-grid',
    ids: [UNSHARE_MASTERS, UNSHARE_CELLS],
    books: [editBook(true)],
    expected: {
      result: { refused: 'shared-formula' },
      work: { sheetIndexBuilds: 1, sheetIndexDeltas: 0 },
    },
    run: run([number('A1', 7)]),
  },
  {
    // The existing cell holds a child that the write can neither keep nor replace, so the read
    // of the cell refuses the write before any other read.
    check: 'store.edit.value.wrapped-cell',
    ids: [APPLY_OP_PRESENT, APPLY_OPS_INDEX],
    books: [wrappedBook],
    expected: {
      result: { refused: 'cell-alternate-content' },
      work: { sheetIndexBuilds: 1, arrayRangesBuilds: 0 },
    },
    run: run([number('B3', 7)]),
  },
  {
    // The flag is set already: the flag check reads the workbook index and skips the scan.
    check: 'store.edit.value.flag-set',
    ids: [APPLY_OPS_BOOK],
    books: [flaggedBook],
    expected: {
      result: {
        cells: [
          'A1||shared:0:B1+1|2',
          'B1|||1',
          'A2||shared:0:|3',
          'B2|||2',
          'C2|1||7',
          'A3||shared:0:|4',
          'B3|||3',
        ],
        inverse: 1,
        effects: [],
      },
      work: { sheetIndexBuilds: 1, workbookFormulaChecks: 0, formulaScans: 0 },
    },
    run: run([number('C2', 7)]),
  },
  {
    check: 'store.edit.structure.insert-row-2',
    ids: [MOVE_CELLS, MOVE_ROWS],
    books: [editBook(false)],
    expected: {
      result: {
        cells: [
          'A1||shared:0:B1+1|2',
          'B1|||1',
          'A3||shared:0:|3',
          'B3|||2',
          'A4||shared:0:|4',
          'B4|||3',
        ],
        inverse: 1,
        effects: ['setFullCalcOnLoad'],
      },
      work: { sheetIndexBuilds: 1, structureSheetVisits: 1, childNodesCopied: 4 },
    },
    run: run([{ op: 'insertRows', sheet: 'S', start: 2, count: 1 }]),
  },
  {
    check: 'store.edit.structure.insert-row-3',
    ids: [MOVE_CELLS, MOVE_ROWS],
    books: [editBook(false)],
    expected: {
      result: {
        cells: [
          'A1||shared:0:B1+1|2',
          'B1|||1',
          'A2||shared:0:|3',
          'B2|||2',
          'A4||shared:0:|4',
          'B4|||3',
        ],
        inverse: 1,
        effects: ['setFullCalcOnLoad'],
      },
      work: { sheetIndexBuilds: 1, structureSheetVisits: 1, childNodesCopied: 4 },
    },
    run: run([{ op: 'insertRows', sheet: 'S', start: 3, count: 1 }]),
  },
  // The hidden flag of the record decides the delete, and the row above the new record gives its
  // cell format. A filter edit builds the index one time, as an edit of a sheet with no filter.
  {
    check: 'store.edit.filter.delete-shown-record',
    ids: [RECORD_EDIT],
    books: [filterBook],
    expected: {
      result: {
        cells: ['A1|||1', 'A2|||3', 'A3|||4'],
        inverse: 1,
        effects: [],
      },
      work: FILTER_WORK,
    },
    run: run([{ op: 'deleteRows', sheet: 'S', start: 2, count: 1 }]),
  },
  {
    check: 'store.edit.filter.delete-hidden-record',
    ids: [RECORD_EDIT],
    books: [filterBook],
    expected: { result: { refused: 'filter-hidden-record' }, work: FILTER_WORK },
    run: run([{ op: 'deleteRows', sheet: 'S', start: 3, count: 1 }]),
  },
  {
    check: 'store.edit.filter.insert-below-a-format',
    ids: [NEW_RECORD],
    books: [filterBook],
    expected: {
      result: {
        cells: ['A1|||1', 'A2|1||2', 'A3|1||', 'A4|||3', 'A5|||4'],
        inverse: 1,
        effects: [],
      },
      work: FILTER_WORK,
    },
    run: run([{ op: 'insertRows', sheet: 'S', start: 3, count: 1 }]),
  },
  {
    check: 'store.edit.filter.insert-below-no-format',
    ids: [NEW_RECORD],
    books: [filterBook],
    expected: {
      result: {
        cells: ['A1|||1', 'A2|1||2', 'A3|||3', 'A5|||4'],
        inverse: 1,
        effects: [],
      },
      work: FILTER_WORK,
    },
    run: run([{ op: 'insertRows', sheet: 'S', start: 4, count: 1 }]),
  },
];
