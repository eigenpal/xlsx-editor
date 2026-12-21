// The formula bar reads the child. The clear command checks its master.
// x:f (CT_CellFormula, ECMA-376 Part 1, 18.3.1.40) uses an unsigned integer for si.
// The shared value of t (ST_CellFormulaType, 18.18.6) identifies the shared formulas.
// The master overrides the child text. Move A1 references (18.17.2.3.1) after decoding
// ST_Formula (18.18.35) and preserve literal escapes from ST_Xstring (22.9.2.19).
import { c, row, type FixtureWorkbook } from '../../fixtures/builder.ts';
import { EN_US } from '../../../packages/core/src/cascade/index.ts';
import { cellContent } from '../../../packages/core/src/editor/cell-content.ts';
import { clearRangeBlocker } from '../../../packages/core/src/store/store/clear-range.ts';
import { workbookIndex } from '../../../packages/core/src/store/workbook/workbook-index.ts';
import { consumerId, sheet, sheetXml, type StoreCase } from './kit.ts';

const site = (symbol: string) =>
  consumerId('store/store/shared-formulas.ts', symbol, 'store.sheetIndex', 1);

export const GROUPS = site('sharedGroups');
export const TEXT = site('sharedFormulaText');
export const MASTERS = site('readMasters');
export const BLOCKER = site('unshareBlocker');

const CLEAR = ['clearRangeBlocker', 'masterCellsBuilds', 'sheetIndexBuilds'];
export const SHARED_CONSUMERS: Readonly<Record<string, readonly string[]>> = {
  [GROUPS]: ['sheetIndexBuilds'],
  [TEXT]: ['cellContent', 'sheetIndexBuilds'],
  [MASTERS]: CLEAR,
  [BLOCKER]: CLEAR,
};

// x:c/@s (CT_Cell, ECMA-376 Part 1, 18.3.1.4) indexes x:cellXfs (CT_CellXfs, 18.8.10).
// The stored value in x:v (18.3.1.96) differs from both the formula and the child text.
const TWO_PLACES =
  '<xf numFmtId="2" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>';

// Only the second master's index changes in the duplicate case. Both ranges stay disjoint.
export function sharedBook(
  variant: 'valid' | 'duplicate' | 'missing-format' = 'valid'
): FixtureWorkbook {
  return {
    sheets: [
      sheet(
        'S',
        row(1, [
          c('A1', 2),
          c('B1', 4),
          '<c r="C1" s="1"><f t="shared" si="7" ref="C1:D1">_x0041_1&amp;"_x005F_x0041_"</f><v>4</v></c>',
          '<c r="D1" s="1"><f t="shared" si="07">99</f><v>8</v></c>',
          `<c r="E1"><f t="shared" si="${variant === 'duplicate' ? '007' : '9'}" ref="E1:F1">A$1+1</f><v>3</v></c>`,
          '<c r="F1"><f t="shared" si="09"/><v>5</v></c>',
        ])
      ),
    ],
    styles: { cellXfs: variant === 'missing-format' ? [] : [TWO_PLACES] },
  };
}

const INDEX = { sheetIndexBuilds: 1, sheetIndexCells: 6 };
const MASTER_WORK = { ...INDEX, masterCellsBuilds: 1, masterCellsVisits: 6 };
const display: StoreCase['run'] = ([pkg], call) => {
  const index = workbookIndex(pkg!)!;
  const show = call('cellContent', (at: { row: number; col: number }) =>
    cellContent(pkg!, index, index.sheets[0]!.partName, at, EN_US)
  );
  return [show({ row: 0, col: 3 }), show({ row: 0, col: 3 })];
};

const clear: StoreCase['run'] = ([pkg], call) => {
  const part = sheetXml(pkg!);
  const check = call('clearRangeBlocker', clearRangeBlocker);
  const read = () => {
    const why = check(part, 'S', [0, 2, 0, 2]);
    return why ? [why.code, why.subject, why.causeCell, why.masterCell, why.detail] : null;
  };
  return [read(), read()];
};

const duplicate = [
  'shared-formula',
  'S!C1:D1',
  'S!C1',
  'S!C1',
  'C1 is one of two masters of shared formula 7',
];

export const SHARED_CASES: readonly StoreCase[] = [
  {
    check: 'store.shared.display.child',
    ids: [GROUPS, TEXT],
    books: [sharedBook()],
    expected: { result: ['=B1&"_x0041_"', '=B1&"_x0041_"'], work: INDEX },
    run: display,
  },
  {
    check: 'store.shared.display.duplicate',
    ids: [GROUPS, TEXT],
    books: [sharedBook('duplicate')],
    expected: { result: ['8', '8'], work: INDEX },
    run: display,
  },
  {
    check: 'store.shared.clear.master',
    ids: [GROUPS, MASTERS, BLOCKER],
    books: [sharedBook()],
    expected: { result: [null, null], work: MASTER_WORK },
    run: clear,
  },
  {
    check: 'store.shared.clear.duplicate',
    ids: [GROUPS, MASTERS, BLOCKER],
    books: [sharedBook('duplicate')],
    expected: { result: [duplicate, duplicate], work: MASTER_WORK },
    run: clear,
  },
];
