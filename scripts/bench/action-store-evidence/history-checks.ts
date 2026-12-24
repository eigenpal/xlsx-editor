// Runtime evidence for the reads of the history charge (change `workbook-action-performance`,
// task 4.3): `store/store/history-charge.ts#inverseCharge` reads the workbook index and the sheet
// index of the package after an edit, to find the row that each `restoreRow` op compares with.
// A check opens a workbook in a store with a byte limit, makes edits through
// `WorkbookDocumentStore.transact`, and gives the outcome, the kept entries and the charged
// bytes of the history. The work is the nodes that the charge read and the entries that the
// limits dropped, and the nodes and the list slots that the charge read, in each direction. The
// bytes of each entry after its undo and its redo are the charges of its actual entry then. The
// wide rows of 8, 32, 128 and 512 cells read a fixed number of slots for each cell of the row,
// and charge one reference of the old child list for each cell, times the charge factor.
//
// The content, by ECMA-376 Part 1: `x:row` (`CT_Row`, 18.3.1.73) and `x:c` (`CT_Cell`,
// 18.3.1.4) in `x:sheetData` (`CT_SheetData`, 18.3.1.80), and `x:mergeCell` (`CT_MergeCell`,
// 18.3.1.54).

import { c, row, type FixtureWorkbook } from '../../fixtures/builder.ts';
import type { XlsxPackage } from '../../../packages/core/src/store/package/package.ts';
import { WorkbookDocumentStore } from '../../../packages/core/src/store/store/document-store.ts';
import type { WorkbookOp } from '../../../packages/core/src/store/store/ops.ts';
import { historyTestRecorder } from '../../../packages/core/src/store/store/history-charge.ts';
import { consumerId, sheet, type StoreCase } from './kit.ts';

const HISTORY_IDS = [
  consumerId('store/store/history-charge.ts', 'inverseCharge', 'store.workbookIndex', 1),
  consumerId('store/store/history-charge.ts', 'inverseCharge', 'store.sheetIndex', 1),
];

/**
 * The read of `transact` that checks the sheet names of the history options against the
 * worksheets (`unknownHistorySheet`), before the charge.
 */
const TRANSACT_ID = consumerId(
  'store/store/document-store.ts',
  'WorkbookDocumentStore.transact',
  'store.workbookIndex',
  1
);

/**
 * The read of the charge that resolves sheet names in the workbook that an undo puts back, when
 * the entry restores the workbook part: a rename in the same transaction as a row edit.
 */
const RENAMED_ID = consumerId(
  'store/store/history-charge.ts',
  'inverseCharge',
  'store.workbookIndex',
  2
);

/**
 * The reads of the store that find the entry that created the shared string table, and the
 * items that a later edit appends to it (`#reserveSharedStrings`).
 */
const TABLE_IDS = [
  consumerId('store/store/history-charge.ts', 'holdsSharedStrings', 'store.workbookIndex', 1),
  consumerId('store/store/history-charge.ts', 'sharedStringsGrowth', 'store.workbookIndex', 1),
];

/** The consumer IDs of the history charge, each with the calls that every record must show. */
export const HISTORY_CONSUMERS: Readonly<Record<string, readonly string[]>> = Object.fromEntries([
  ...[...HISTORY_IDS, RENAMED_ID, ...TABLE_IDS].map((id) => [
    id,
    ['transact', 'historyChargeNodes'],
  ]),
  [TRANSACT_ID, ['transact']],
]);

const COLS = 'ABCDE';
/** Ten rows of five numbers. */
const historyBook: FixtureWorkbook = {
  sheets: [
    sheet(
      'S',
      Array.from({ length: 10 }, (_, r) =>
        row(
          r + 1,
          Array.from({ length: 5 }, (_, k) => c(`${COLS[k]}${r + 1}`, (r + 1) * 10 + k))
        )
      ).join('')
    ),
  ],
};

const value = (ref: string, v: number): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'S',
  ref,
  value: { type: 'number', value: v },
});

const recorder = historyTestRecorder();

/** Applies each group of ops in a store with `limit` bytes; a group may be `undo` or `redo`. */
const historyRun =
  (
    limit: number,
    groups: readonly (readonly WorkbookOp[] | 'undo' | 'redo')[],
    sheetName?: string
  ): StoreCase['run'] =>
  ([pkg], call) => {
    const store = new WorkbookDocumentStore(pkg as XlsxPackage, { historyByteLimit: limit });
    const options = sheetName === undefined ? {} : { sheet: sheetName };
    const transact = call('transact', (ops: readonly WorkbookOp[]) => store.transact(ops, options));
    const undo = call('undo', () => store.undo());
    const redo = call('redo', () => store.redo());
    let last = 'ok';
    for (const g of groups) {
      const r = g === 'undo' ? undo() : g === 'redo' ? redo() : transact(g);
      last = r.ok ? 'ok' : r.rejection.code;
    }
    const h = recorder.of(store);
    return [last, h.entries, h.bytes];
  };

const LARGE = 64 * 2 ** 20;

/** The column name of 0-based column `i`, for up to 702 columns. */
const column = (i: number): string =>
  (i >= 26 ? String.fromCharCode(64 + Math.floor(i / 26)) : '') +
  String.fromCharCode(65 + (i % 26));

/** Row 1 of `n` numbers: a wide row, whose child list the charge reads. */
const wideBook = (n: number): FixtureWorkbook => ({
  sheets: [
    sheet(
      'S',
      row(
        1,
        Array.from({ length: n }, (_, i) => c(`${column(i)}1`, i))
      )
    ),
  ],
});

/**
 * One cell of a row of `n` cells. Each direction reads the old child list, the set of the new
 * one, and the new list once more to find the copy of the replaced cell: three slots for each
 * cell of the row, in each direction, besides the replaced cell itself.
 */
const wideCase = (n: number, bytes: number, nodes: number, slots: number): StoreCase => ({
  check: `store.history.row-${n}`,
  ids: HISTORY_IDS,
  books: [wideBook(n)],
  expected: {
    result: ['ok', 1, bytes],
    work: { historyChargeNodes: nodes, historyChargeSlots: slots, historyEvictions: 0 },
  },
  run: historyRun(LARGE, [[value('B1', 99)]]),
});
const ROW_5 = Array.from({ length: 5 }, (_, k) => value(`${COLS[k]}20`, k));
const MIXED: readonly WorkbookOp[] = [
  { op: 'clearValues', sheet: 'S', ref: 'A1:C1' },
  { op: 'mergeCells', sheet: 'S', ref: 'G1:H1' },
];
/** The charge of the mixed entry after an undo and a redo, its largest. */
const MIXED_AGAIN = 3900;
/** A row edit, then a rename of its sheet: the undo puts back the name first, then the row. */
const RENAMED: readonly WorkbookOp[] = [
  value('B3', 7),
  { op: 'renameSheet', sheet: 'S', name: 'X' },
];
/** The first text of a workbook with no shared string table, then a longer text. */
const text = (ref: string, v: string): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'S',
  ref,
  value: { type: 'string', value: v },
});
const TABLE: readonly (readonly WorkbookOp[])[] = [
  [text('A1', 'first')],
  [text('B1', 'b'.repeat(500))],
];
/**
 * A limit that keeps both entries as admitted, but not the first one with the later item: 1 byte
 * below its charge after its undo, 7175 bytes.
 */
const TABLE_LIMIT = 7174;

/**
 * The least limit that admits the renamed entry: its redo charge, its reference edit, and the
 * room for the stale flag that a later formula edit can set in the workbook part it restores.
 */
const RENAMED_LEAST = 3083;

export const HISTORY_CASES: readonly StoreCase[] = [
  {
    // A history sheet name that is not a worksheet: refused before the charge.
    check: 'store.history.unknown-sheet',
    ids: [TRANSACT_ID],
    books: [historyBook],
    expected: {
      result: ['unknown-sheet', 0, 0],
      work: { historyChargeNodes: 0, historyChargeSlots: 0 },
    },
    run: historyRun(LARGE, [[value('B3', 7)]], 'Nope'),
  },
  {
    // One cell of a row of five: the charge holds that cell and the row, not the other cells.
    check: 'store.history.cell',
    ids: [...HISTORY_IDS, TRANSACT_ID],
    books: [historyBook],
    expected: {
      result: ['ok', 1, 1235],
      work: { historyChargeNodes: 8, historyChargeSlots: 44, historyEvictions: 0 },
    },
    run: historyRun(LARGE, [[value('B3', 7)]]),
  },
  {
    // Three entries on the same row: each is charged for the cell that it replaced.
    check: 'store.history.same-row',
    ids: HISTORY_IDS,
    books: [historyBook],
    expected: {
      result: ['ok', 3, 3705],
      work: { historyChargeNodes: 24, historyChargeSlots: 132, historyEvictions: 0 },
    },
    run: historyRun(LARGE, [[value('A3', 1)], [value('B3', 2)], [value('C3', 3)]]),
  },
  {
    // A merge keeps `x:sheetData`: the earlier part is charged for its merge list, and for the
    // shells of its root and of `x:sheetData` and `x:dimension`, which a later undo can copy.
    check: 'store.history.merge',
    ids: HISTORY_IDS,
    books: [historyBook],
    expected: {
      result: ['ok', 1, 820],
      work: { historyChargeNodes: 6, historyChargeSlots: 41, historyEvictions: 0 },
    },
    run: historyRun(LARGE, [[{ op: 'mergeCells', sheet: 'S', ref: 'G1:H2' }]]),
  },
  {
    // A paste into an empty row, then its undo: the redo entry holds the pasted row. The undo
    // reuses the charge of the paste, which read both directions.
    check: 'store.history.undo-grows',
    ids: HISTORY_IDS,
    books: [historyBook],
    expected: {
      result: ['ok', 1, 5275],
      work: {
        historyChargeNodes: 16,
        historyChargeSlots: 21,
        historyChargeReuses: 1,
        historyEvictions: 0,
      },
    },
    run: historyRun(LARGE, [ROW_5, 'undo']),
  },
  {
    // The same paste, then one cell, and the undo of both. The first undo reuses the charge of
    // the cell. The second one starts from a package that no charge of the paste read, so it
    // reads the undo walk of the moved entry (`inverseCharge`, `undoOnly`).
    check: 'store.history.undo-older',
    ids: HISTORY_IDS,
    books: [historyBook],
    expected: {
      result: ['ok', 2, 6513],
      work: {
        historyChargeNodes: 40,
        historyChargeSlots: 86,
        historyChargeReuses: 1,
        historyEvictions: 0,
      },
    },
    run: historyRun(LARGE, [ROW_5, [value('B3', 7)], 'undo', 'undo']),
  },
  {
    // A limit below the charge of one cell: the edit is refused and the history stays empty.
    check: 'store.history.refused',
    ids: HISTORY_IDS,
    books: [historyBook],
    expected: {
      result: ['history-limit', 0, 0],
      work: { historyChargeNodes: 8, historyChargeSlots: 44, historyEvictions: 0 },
    },
    run: historyRun(1000, [[value('B3', 7)]]),
  },
  {
    // Two writes to one cell and one to its neighbor in one transaction: the row is held by
    // three ops, and the content that they share is charged once.
    check: 'store.history.repeat-row',
    ids: HISTORY_IDS,
    books: [historyBook],
    expected: {
      result: ['ok', 1, 2110],
      work: { historyChargeNodes: 14, historyChargeSlots: 66, historyEvictions: 0 },
    },
    run: historyRun(LARGE, [[value('A3', 1), value('B3', 2), value('A3', 3)]]),
  },
  {
    // A clear on row 1 and a merge: one transaction restores the sheet part by rows and whole.
    // The charge reads the entry after an undo and a redo too, and copies the row list once.
    // After the undo and the redo, the entry holds the copies that they made, so no move reuses
    // a charge. Each reads the undo walk of the moved entry only (`inverseCharge`, `undoOnly`).
    check: 'store.history.mixed',
    ids: HISTORY_IDS,
    books: [historyBook],
    expected: {
      result: ['ok', 1, 3900],
      work: { historyChargeNodes: 46, historyChargeSlots: 344, historyEvictions: 0 },
    },
    run: historyRun(LARGE, [MIXED, 'undo', 'redo']),
  },
  {
    // The same entry with a limit 1 byte below its charge after the undo and the redo: the
    // transaction is refused before anything changes.
    check: 'store.history.mixed-refused',
    ids: HISTORY_IDS,
    books: [historyBook],
    expected: {
      result: ['history-limit', 0, 0],
      work: { historyChargeNodes: 29, historyChargeSlots: 199, historyEvictions: 0 },
    },
    run: historyRun(MIXED_AGAIN - 1, [MIXED]),
  },
  {
    // The renamed entry: the row restore names the sheet as the workbook part that the undo puts
    // back names it, and is charged for its cell, with the workbook part. The charge also reads
    // the stale flag of the workbook part in place and of the part that the undo puts back, and
    // the cells of the changed row, to find a formula and a changed value.
    check: 'store.history.renamed',
    ids: [...HISTORY_IDS, RENAMED_ID],
    books: [historyBook],
    expected: {
      result: ['ok', 1, 2948],
      work: { historyChargeNodes: 18, historyChargeSlots: 154, historyEvictions: 0 },
    },
    run: historyRun(LARGE, [RENAMED]),
  },
  {
    // The same entry with a limit 1 byte below the least that admits it: refused before
    // anything changes.
    check: 'store.history.renamed-refused',
    ids: [...HISTORY_IDS, RENAMED_ID],
    books: [historyBook],
    expected: {
      result: ['history-limit', 0, 0],
      work: { historyChargeNodes: 18, historyChargeSlots: 154, historyEvictions: 0 },
    },
    run: historyRun(RENAMED_LEAST - 1, [RENAMED]),
  },
  {
    // The first text creates the shared string table; a later text appends an item, which the
    // charge of the first entry after its undo holds too. Both entries fit. The charge also reads
    // the parts and the changed rows that decide if the undo drops a calculation chain.
    check: 'store.history.table-grows',
    ids: TABLE_IDS,
    books: [historyBook],
    expected: {
      result: ['ok', 2, 3335],
      work: { historyChargeNodes: 29, historyChargeSlots: 283, historyEvictions: 0 },
    },
    run: historyRun(LARGE, TABLE),
  },
  {
    // The same edits with a limit below the grown charge of the first entry: the later text
    // drops the first entry as the oldest when it commits.
    check: 'store.history.table-evicts',
    ids: TABLE_IDS,
    books: [historyBook],
    expected: {
      result: ['ok', 1, 1235],
      work: { historyChargeNodes: 29, historyChargeSlots: 283, historyEvictions: 1 },
    },
    run: historyRun(TABLE_LIMIT, TABLE),
  },
  wideCase(8, 1263, 8, 62),
  wideCase(32, 1503, 8, 206),
  wideCase(128, 2463, 8, 782),
  wideCase(512, 6303, 8, 3086),
];
