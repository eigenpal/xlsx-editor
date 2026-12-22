// The reads of the note of a paste below a table (`editor/paste-below-table.ts`): it reads the
// workbook after the paste, so the index of the changed sheet follows the paste and is not built
// again. The table range is `x:table/@ref` (`CT_Table`, ECMA-376 Part 1, 18.5.1.2). The host is
// the clipboard with a live store and no mounted surface (`copy-checks.ts`).
import { pasteBelowTable } from '../../../packages/core/src/editor/paste-below-table.ts';
import { WorkbookDocumentStore } from '../../../packages/core/src/store/store/document-store.ts';
import { c, NS_R, NS_X, row, type FixtureWorkbook } from '../../fixtures/builder.ts';
import { TABLE_CONTENT_TYPE } from '../../fixtures/table-cases.ts';
import { clipboardOf } from './copy-checks.ts';
import { consumerId, firstSheet, type StoreCase } from './kit.ts';

const site = (reader: string) =>
  consumerId('editor/paste-below-table.ts', 'notePaste', `store.${reader}`, 1);
const SHEET = site('sheetIndex');
const BOOK = site('workbookIndex');
const PASTE = ['paste', 'sheetIndexBuilds'];
export const PASTE_CONSUMERS: Readonly<Record<string, readonly string[]>> = {
  [SHEET]: PASTE,
  [BOOK]: PASTE,
};

/** The table `Fruit` at `A1:B3` of the sheet `S`, with `below` in the rows after it. */
function fruitBook(below = ''): FixtureWorkbook {
  const xml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<table xmlns="${NS_X}" id="1" name="Fruit" displayName="Fruit" ref="A1:B3">` +
    '<tableColumns count="2"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Qty"/>' +
    '</tableColumns></table>';
  return {
    sheets: [
      {
        name: 'S',
        rows:
          row(1, [c('A1', 'Item'), c('B1', 'Qty')]) +
          row(2, [c('A2', 'Apples'), c('B2', 3)]) +
          row(3, [c('A3', 'Pears'), c('B3', 5)]) +
          below,
        afterPageSetup: '<tableParts count="1"><tablePart r:id="rIdT1"/></tableParts>',
        rels: [['rIdT1', `${NS_R}/table`, '../tables/table1.xml']],
      },
    ],
    extraParts: [['xl/tables/table1.xml', TABLE_CONTENT_TYPE, new TextEncoder().encode(xml)]],
  };
}

/** Paste `text` at row `row` of column A and give the notice. */
const pasteRun =
  (row: number, text: string): StoreCase['run'] =>
  ([pkg], call) => {
    const store = new WorkbookDocumentStore(pkg!);
    const { clipboard, select, edits } = clipboardOf(store);
    const result = call('paste', (at: { row: number; col: number }, data: string) => {
      select(at);
      return clipboard.paste({ text: data });
    })({ row, col: 0 }, text);
    return [result.ok, store.revision, pasteBelowTable(edits, store, firstSheet(store.package))];
  };

const FRUIT = { table: 'Fruit', range: 'A1:B3', count: 1 };
// One index of the opened sheet. The transaction gives it one change, whatever the cells of the
// changed row, and the note reads that index. A paste that changes no cell gives no change.
const work = (changes: number) => ({ sheetIndexBuilds: 1, sheetIndexDeltas: changes });

export const PASTE_CASES: readonly StoreCase[] = [
  {
    check: 'store.paste.below-table.adjacent',
    ids: [SHEET, BOOK],
    books: [fruitBook()],
    expected: { result: [true, 1, FRUIT], work: work(1) },
    run: pasteRun(3, 'Plums\t4'),
  },
  {
    check: 'store.paste.below-table.later-batch',
    ids: [SHEET, BOOK],
    books: [fruitBook(row(4, [c('A4', 'Plums'), c('B4', 4)]))],
    expected: { result: [true, 1, FRUIT], work: work(1) },
    run: pasteRun(4, 'Figs\t6'),
  },
  {
    check: 'store.paste.below-table.gap',
    ids: [SHEET, BOOK],
    books: [fruitBook()],
    expected: { result: [true, 1, null], work: work(1) },
    run: pasteRun(4, 'Figs\t6'),
  },
  {
    check: 'store.paste.below-table.empty-cell',
    ids: [SHEET, BOOK],
    books: [fruitBook()],
    expected: { result: [true, 0, null], work: work(0) },
    run: pasteRun(3, "'"),
  },
];
