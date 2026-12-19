// Runtime evidence for the store reads of a clear of values (`store/store/clear-range.ts`):
// `clearBlocker`, `clearRangeBlocker` and `clearRange`, which read the sheet index, the cached
// lists of the cells that refuse a clear and of the formula range masters, and the cell formats.
// Each site has a positive check and a fault control with another outcome. A result names cells
// by their reference, read from the XML of the result, never from a cache of the store.
//
// The content, by ECMA-376 Part 1: a shared formula master `x:f/@t="shared"` with `@ref` and its
// children with the same `@si` (18.3.1.40, `CT_CellFormula`), a cell value that only a choice of
// `mc:AlternateContent` holds (Part 3, 9.2), and the cell format index `x:c/@s` into `x:cellXfs`
// (18.3.1.4, `CT_Cell`; 18.8.10, `CT_CellXfs`).

import type { FixtureWorkbook } from '../../fixtures/builder.ts';
import type { XlsxPackage } from '../../../packages/core/src/store/package/package.ts';
import { attr, child, children, textOf } from '../../../packages/core/src/store/package/query.ts';
import type { XmlPart } from '../../../packages/core/src/store/package/tree.ts';
import {
  clearBlocker,
  clearRange,
  clearRangeBlocker,
} from '../../../packages/core/src/store/store/clear-range.ts';
import { consumerId, firstSheet, sheet, sheetXml, type StoreCase } from './kit.ts';

const site = (symbol: string, reader: string, n: number) =>
  consumerId('store/store/clear-range.ts', symbol, `store.${reader}`, n);

const BLOCKER_LIST = site('clearBlocker', 'blockedCells', 1);
const BLOCKER_INDEX = site('clearBlocker', 'sheetIndex', 1);
const RANGE_MASTERS = site('clearRangeBlocker', 'masterCells', 1);
const RANGE_INDEX = site('clearRangeBlocker', 'sheetIndex', 1);
const CLEAR_MASTERS = site('clearRange', 'masterCells', 1);
const CLEAR_INDEX = site('clearRange', 'sheetIndex', 1);
const CLEAR_UNSHARED = site('clearRange', 'sheetIndex', 2);
const CLEAR_STYLES = site('clearRange', 'styleLists', 1);

/** The consumer IDs of the clear, each with the calls that every record must show. */
export const CLEAR_CONSUMERS: Readonly<Record<string, readonly string[]>> = {
  [BLOCKER_LIST]: ['clearBlocker', 'blockedCellsBuilds'],
  [BLOCKER_INDEX]: ['clearBlocker', 'sheetIndexBuilds'],
  [RANGE_MASTERS]: ['clearRangeBlocker', 'masterCellsBuilds'],
  [RANGE_INDEX]: ['clearRangeBlocker', 'sheetIndexBuilds'],
  [CLEAR_MASTERS]: ['clearRange', 'masterCellsBuilds'],
  [CLEAR_INDEX]: ['clearRange', 'sheetIndexBuilds'],
  [CLEAR_UNSHARED]: ['clearRange', 'sheetIndexBuilds'],
  [CLEAR_STYLES]: ['clearRange', 'sheetIndexBuilds'],
};

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
/** B1 holds its formula only in a choice of `mc:AlternateContent`: a clear cannot keep it. */
const WRAPPED_VALUE =
  `<c r="B1"><mc:AlternateContent xmlns:mc="${MC}" xmlns:x14="urn:example:x14">` +
  '<mc:Choice Requires="x14"><f>1+1</f></mc:Choice></mc:AlternateContent></c>';

const blockerBook = (wrapped: boolean): FixtureWorkbook => ({
  sheets: [
    sheet(
      'S',
      `<row r="1"><c r="A1"><v>1</v></c>${wrapped ? WRAPPED_VALUE : '<c r="B1"><v>2</v></c>'}</row>`
    ),
  ],
});

/**
 * A shared formula over A1:A3 with its master in A1, values in B, a cell format on B2, and a row
 * format on row 3 (`x:row/@s`, 18.3.1.73), which a cleared cell of the row keeps. With
 * `unreadable`, the text of the master has an open parenthesis, so the children cannot be
 * written as their own formulas.
 */
const sharedBook = (unreadable: boolean): FixtureWorkbook => {
  const text = unreadable ? 'SUM(' : 'B1+1';
  return {
    sheets: [
      sheet(
        'S',
        `<row r="1"><c r="A1"><f t="shared" si="0" ref="A1:A3">${text}</f><v>2</v></c><c r="B1"><v>1</v></c></row>` +
          `<row r="2"><c r="A2"><f t="shared" si="0"/><v>3</v></c><c r="B2" s="1"><v>2</v></c></row>` +
          `<row r="3" s="1" customFormat="1"><c r="A3"><f t="shared" si="0"/><v>4</v></c><c r="B3"><v>3</v></c></row>`
      ),
    ],
    styles: { cellXfs: ['<xf numFmtId="2" fontId="0" fillId="0" borderId="0" xfId="0"/>'] },
  };
};

/** Each cell of a sheet as its reference, formula and value, read from the XML alone. */
function cellsOf(part: XmlPart): string[] {
  const out: string[] = [];
  for (const r of children(child(part.root, 'x:sheetData'), 'x:row'))
    for (const c of children(r, 'x:c')) {
      const f = child(c, 'x:f');
      const formula = f ? `${attr(f, 't') ?? ''}:${attr(f, 'si') ?? ''}:${textOf(f)}` : '';
      out.push(`${attr(c, 'r')}|${attr(c, 's') ?? ''}|${formula}|${textOf(child(c, 'x:v'))}`);
    }
  return out;
}

/** The result of a clear: refused with its code, or the cells of the sheet and the undo ops. */
function clearOutcome(pkg: XlsxPackage, r: ReturnType<typeof clearRange>): unknown {
  if (!r.ok) return { refused: r.rejection.code };
  const part = r.pkg.parts.get(firstSheet(pkg));
  if (part?.kind !== 'xml') throw new Error('the cleared sheet is not XML');
  return { cells: cellsOf(part.xml), inverse: r.inverse.length, formula: r.formula };
}

export const CLEAR_CASES: readonly StoreCase[] = [
  {
    check: 'store.clear.blocker.wrapped-value',
    ids: [BLOCKER_LIST, BLOCKER_INDEX],
    books: [blockerBook(true)],
    expected: {
      result: {
        code: 'cell-alternate-content',
        subject: 'S!B1',
        detail: 'B1 has the child mc:AlternateContent, which the edit can neither keep nor replace',
      },
      work: { sheetIndexBuilds: 1, blockedCellsBuilds: 1, blockedCellsVisits: 2 },
    },
    run: ([pkg], call) => call('clearBlocker', clearBlocker)(sheetXml(pkg!), 'S', [0, 0, 0, 1]),
  },
  {
    check: 'store.clear.blocker.plain',
    ids: [BLOCKER_LIST, BLOCKER_INDEX],
    books: [blockerBook(false)],
    expected: {
      result: null,
      work: { sheetIndexBuilds: 1, blockedCellsBuilds: 1, blockedCellsVisits: 2 },
    },
    run: ([pkg], call) => call('clearBlocker', clearBlocker)(sheetXml(pkg!), 'S', [0, 0, 0, 1]),
  },
  {
    check: 'store.clear.range-blocker.unshares',
    ids: [RANGE_MASTERS, RANGE_INDEX],
    books: [sharedBook(false)],
    expected: {
      result: null,
      work: { sheetIndexBuilds: 1, masterCellsBuilds: 1, masterCellsVisits: 6 },
    },
    run: ([pkg], call) =>
      call('clearRangeBlocker', clearRangeBlocker)(sheetXml(pkg!), 'S', [0, 0, 0, 0]),
  },
  {
    check: 'store.clear.range-blocker.unreadable-master',
    ids: [RANGE_MASTERS, RANGE_INDEX],
    books: [sharedBook(true)],
    expected: {
      result: {
        code: 'shared-formula',
        detail: 'A1 holds a shared formula whose text cannot be read (unbalanced at 4)',
        subject: 'S!A1:A3',
        causeCell: 'S!A1',
        causeUnreadable: true,
        masterCell: 'S!A1',
      },
      work: { sheetIndexBuilds: 1, masterCellsBuilds: 1, masterCellsVisits: 6 },
    },
    run: ([pkg], call) =>
      call('clearRangeBlocker', clearRangeBlocker)(sheetXml(pkg!), 'S', [0, 0, 0, 0]),
  },
  {
    check: 'store.clear.range.master',
    ids: [CLEAR_MASTERS, CLEAR_INDEX, CLEAR_UNSHARED, CLEAR_STYLES],
    books: [sharedBook(false)],
    expected: {
      result: {
        cells: ['A2||::B2+1|3', 'B2|1||2', 'A3||::B3+1|4', 'B3|||3'],
        inverse: 3,
        formula: true,
      },
      work: { sheetIndexBuilds: 2, masterCellsBuilds: 1, sheetIndexDeltas: 1 },
    },
    run: ([pkg], call) => clearOutcome(pkg!, call('clearRange', clearRange)(pkg!, 'S', 'A1:B1')),
  },
  {
    check: 'store.clear.range.values',
    ids: [CLEAR_MASTERS, CLEAR_INDEX, CLEAR_UNSHARED, CLEAR_STYLES],
    books: [sharedBook(false)],
    expected: {
      result: {
        cells: [
          'A1||shared:0:B1+1|2',
          'B1|||1',
          'A2||shared:0:|3',
          'B2|1||',
          'A3||shared:0:|4',
          'B3|0||',
        ],
        inverse: 2,
        formula: false,
      },
      work: { sheetIndexBuilds: 1, masterCellsBuilds: 1, sheetIndexDeltas: 1 },
    },
    run: ([pkg], call) => clearOutcome(pkg!, call('clearRange', clearRange)(pkg!, 'S', 'B2:B3')),
  },
];
