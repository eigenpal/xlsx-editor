// A conditional sum can group payments by the text in x:si (CT_Rst, ECMA-376 Part 1,
// 18.4.8). Use the index from x:v (ST_Xstring, 18.3.1.96) of an x:c with t="s"
// (CT_Cell, 18.3.1.4). A pattern can match more than one key.
import { row } from '../../fixtures/builder.ts';
import { plainKey } from '../../../packages/core/src/store/structure/typed-keys.ts';
import { cellKey, sheetIndex } from '../../../packages/core/src/store/workbook/sheet-index.ts';
import { consumerId, sheet, sheetXml, type StoreCase } from './kit.ts';

const IDS = ['store.workbookIndex', 'store.sharedStringItems'].map((reader) =>
  consumerId('store/structure/typed-keys.ts', 'plainKey', reader, 1)
);
export const KEY_CONSUMERS: Readonly<Record<string, readonly string[]>> = Object.fromEntries(
  IDS.map((id) => [id, ['plainKey', 'sheetIndexBuilds']])
);

function recordKey(check: string, text: string, expected: string | null): StoreCase {
  return {
    check: 'store.record.key.' + check,
    ids: IDS,
    books: [
      {
        sheets: [sheet('Payments', row(1, ['<c r="A1" t="s"><v>1</v></c>']))],
        strings: ['Equipment', text],
      },
    ],
    expected: {
      result: [expected, expected],
      work: { sheetIndexBuilds: 1, sheetIndexCells: 1 },
    },
    run: ([pkg], call) => {
      const part = sheetXml(pkg!);
      const read = call(
        'plainKey',
        (col: number) => plainKey(pkg!, sheetIndex(part).cells.get(cellKey(0, col))!) ?? null
      );
      return [read(0), read(0)];
    },
  };
}

export const KEY_CASES = [
  recordKey('text', 'Rent_x0020_2', 'Rent 2'),
  recordKey('pattern', 'Rent*', null),
];
