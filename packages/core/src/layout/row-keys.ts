// The columns of the cells of each row of a worksheet, ascending, for the row loops of the window
// layout (`sheet-layout.ts`). An index that `sheetIndex` made keeps them in each row record
// (`store/workbook/row-trie.ts`), so the cost is one lookup for each row, and an edit costs
// nothing here (change `workbook-action-performance`, task 2.2). Any other index object sorts its
// keys once, cached per sheet index, and counts that work.

import { MAX_COLS } from '../store/cell-ref.ts';
import { indexTree, rowRecordOf, type SheetIndex } from '../store/workbook/sheet-index.ts';
import { countWork } from '../store/work-probe.ts';
// Defined as `true` in the package build, so each work probe below is dead code there
// (`work-probe.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

const keyCache = new WeakMap<SheetIndex, (row: number) => Int32Array>();
const NO_COLUMNS = new Int32Array(0);

/**
 * The columns of the cells of each row of a sheet, ascending. An index that `sheetIndex` made
 * keeps them in each row record, so the cost is one lookup for each row, and an edit costs
 * nothing here. Any other index object sorts its keys once, cached per sheet index.
 */
export function sortedKeys(sheet: SheetIndex): (row: number) => Int32Array {
  let keys = keyCache.get(sheet);
  if (keys) return keys;
  if (indexTree(sheet)) keys = (row) => rowRecordOf(sheet, row)?.cols ?? NO_COLUMNS;
  else {
    if (typeof __XLSX_SHIPPING__ === 'undefined') {
      countWork('sortedKeysBuilds');
      countWork('sortedKeysEntries', sheet.cells.size);
    }
    const sorted = Float64Array.from(sheet.cells.keys()).sort();
    const byRow = new Map<number, Int32Array>();
    for (let i = 0; i < sorted.length;) {
      const row = Math.floor(sorted[i]! / MAX_COLS);
      let j = i;
      while (j < sorted.length && Math.floor(sorted[j]! / MAX_COLS) === row) j += 1;
      byRow.set(
        row,
        Int32Array.from(sorted.subarray(i, j), (k) => k - row * MAX_COLS)
      );
      i = j;
    }
    keys = (row) => byRow.get(row) ?? NO_COLUMNS;
  }
  keyCache.set(sheet, keys);
  return keys;
}
