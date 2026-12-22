// Runtime evidence for the two reads that order a typed date by the cell format. `typedInput`
// reads the styles for the format of a General cell, and `cellContent` reads the cell and says
// with a leading apostrophe when its text would read back as a date.
//
// The content, by ECMA-376 Part 1: the custom code `x:numFmt/@formatCode` (18.8.30, `CT_NumFmt`)
// of the `x:xf` that `x:c/@s` names (18.3.1.4, `CT_Cell`), and a date as its serial in the 1900
// date system (18.17.4.1).

import { c, row, type FixtureWorkbook } from '../../fixtures/builder.ts';
import { EN_US } from '../../../packages/core/src/cascade/index.ts';
import { cellContent } from '../../../packages/core/src/editor/cell-content.ts';
import { typedInput } from '../../../packages/core/src/editor/editor-model.ts';
import { workbookIndex } from '../../../packages/core/src/store/workbook/workbook-index.ts';
import { consumerId, sheet, type StoreCase } from './kit.ts';

const TYPED = consumerId('editor/editor-model.ts', 'typedInput', 'store.styleLists', 1);
const CONTENT = consumerId('editor/cell-content.ts', 'cellContent', 'store.sheetIndex', 1);

/** The consumer IDs of the date order, each with the calls that every record must show. */
export const DATE_CONSUMERS: Readonly<Record<string, readonly string[]>> = {
  [TYPED]: ['typedInput', 'sheetIndexBuilds'],
  [CONTENT]: ['cellContent', 'sheetIndexBuilds'],
};

/** A1 is empty and A2 holds text, both with the custom `code`. B1 has the General format. */
const dateBook = (code: string, redefined = false): FixtureWorkbook => ({
  sheets: [
    sheet(
      'S',
      row(1, ['<c r="A1" s="1"/>', c('B1', 1)]) + row(2, [c('A2', '30/12/2026', { s: 1 })])
    ),
  ],
  styles: {
    numFmts: [
      `<numFmt numFmtId="164" formatCode="${code}"/>`,
      ...(redefined ? ['<numFmt numFmtId="14" formatCode="yyyy"/>'] : []),
    ],
    cellXfs: [
      '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
    ],
  },
});

const typed: StoreCase['run'] = ([pkg], call) => {
  const index = workbookIndex(pkg!)!;
  const read = call('typedInput', (col: number, text: string) =>
    typedInput(pkg!, index, index.sheets[0]!.partName, { row: 0, col }, text, EN_US)
  );
  return [read(0, '05/12/2026'), read(0, '30/12/2026'), read(1, '05/12/2026')];
};

const content: StoreCase['run'] = ([pkg], call) => {
  const index = workbookIndex(pkg!)!;
  return call('cellContent', (at: { row: number; col: number }) =>
    cellContent(pkg!, index, index.sheets[0]!.partName, at, EN_US)
  )({ row: 1, col: 0 });
};

const DEC_5 = { value: { type: 'number', value: 46361 } };
const DEC_30 = { value: { type: 'number', value: 46386 } };
const MAY_12 = { value: { type: 'number', value: 46154 } };
const TEXT = { value: { type: 'string', value: '30/12/2026' } };
const WORK = { sheetIndexBuilds: 1, sheetIndexCells: 3 };

export const DATE_CASES: readonly StoreCase[] = [
  {
    // The General cell keeps the order of the locale and takes the built-in short date.
    check: 'store.dates.typed.day-first',
    ids: [TYPED],
    books: [dateBook('dd/mm/yyyy')],
    expected: { result: [DEC_5, DEC_30, { ...MAY_12, numberFormat: { id: 14 } }], work: WORK },
    run: typed,
  },
  {
    // The workbook gives id 14 another code, so the General cell takes the code of the locale.
    check: 'store.dates.typed.month-first',
    ids: [TYPED],
    books: [dateBook('mm/dd/yyyy', true)],
    expected: {
      result: [MAY_12, TEXT, { ...MAY_12, numberFormat: { code: 'mm-dd-yy' } }],
      work: WORK,
    },
    run: typed,
  },
  {
    check: 'store.dates.content.day-first',
    ids: [CONTENT],
    books: [dateBook('dd/mm/yyyy')],
    expected: { result: "'30/12/2026", work: WORK },
    run: content,
  },
  {
    check: 'store.dates.content.month-first',
    ids: [CONTENT],
    books: [dateBook('mm/dd/yyyy')],
    expected: { result: '30/12/2026', work: WORK },
    run: content,
  },
];
