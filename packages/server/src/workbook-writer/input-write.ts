/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A single input change can preserve every x:f position (CT_CellFormula,
// ECMA-376 Part 1, 18.3.1.40). Remember the address and a weak identity
// check. Never keep the command or the previous snapshot alive.
import {
  MAX_ROWS,
  cellMayHoldFormula,
  cellKey,
  indexedCellRows,
  parseCellRef,
  sheetByName,
  type SheetIndex,
  type StoreChange,
} from '@xlsx-editor.dev/core/store';
import { sheetIndexOf, snapshotState, type WorkbookSnapshot } from '../workbook-source/snapshot';

type Address = { sheet: string } & ({ ref: string } | { row: number });
interface InputWrite {
  predecessor: WeakSet<WorkbookSnapshot>;
  address: Address;
  checked: boolean;
}
const inputWrites = new WeakMap<WorkbookSnapshot, InputWrite>();

export function recordInput(
  before: WorkbookSnapshot,
  after: WorkbookSnapshot,
  change: StoreChange
) {
  if (change.ops.length > 4) return;
  let address: Address | undefined;
  for (const op of change.ops) {
    if (op.op === 'setFullCalcOnLoad' || op.op === 'dropCalcChain' || op.op === 'setDimension')
      continue;
    if (address) return;
    if (op.op === 'setCellValue' && op.value.type !== 'formula')
      address = { sheet: op.sheet, ref: op.ref };
    else if (
      op.op === 'restoreRow' &&
      Number.isSafeInteger(op.row) &&
      op.row >= 1 &&
      op.row <= MAX_ROWS
    )
      address = { sheet: op.sheet, row: op.row - 1 };
    else return;
  }
  if (address)
    inputWrites.set(after, { predecessor: new WeakSet([before]), address, checked: false });
}

function sheetOf(snapshot: WorkbookSnapshot, sheet: string) {
  const state = snapshotState(snapshot);
  const item = state && sheetByName(state.book, sheet);
  if (!state || item?.kind !== 'worksheet') return;
  const index = sheetIndexOf(state, item.index);
  return index && !index.problems.length ? index : undefined;
}

// Undo and redo restore the full x:row, including other x:c elements
// (CT_Row and CT_Cell, ECMA-376 Part 1, 18.3.1.73 and 18.3.1.4).
// Check both directions to detect removed and inserted formulas. A different
// formula node also needs a full scan. The graph still checks all readers
// and all formulas of the restored row, including unchanged cells.
function keepsFormulas(source: SheetIndex, target: SheetIndex, row: number, step?: () => void) {
  const rows = indexedCellRows(source, row, row);
  if (!rows) return false;
  for (const cells of rows) {
    step?.();
    if (cells.length > 256) return false;
    for (const { el, col } of cells) {
      step?.();
      if (target.cells.get(cellKey(row, col))?.el !== el && cellMayHoldFormula(el)) return false;
    }
  }
  return true;
}

/** Check the indexes after graph preparation. Publication can use only a checked snapshot pair. */
export function isInputWrite(before: WorkbookSnapshot, after: WorkbookSnapshot, step?: () => void) {
  const input = inputWrites.get(after);
  if (!input?.predecessor.has(before)) return false;
  if (input.checked) return true;
  if (!step) return false;
  if (!matchesInput(before, after, input.address, step)) return false;
  input.checked = true;
  return true;
}

/**
 * A status read can check the same two snapshots before the graph advances. This
 * check never authorizes publication. A calculation must still charge the row visits.
 */
export function keepsPriorFormulas(before: WorkbookSnapshot, after: WorkbookSnapshot): boolean {
  const input = inputWrites.get(after);
  if (!input?.predecessor.has(before)) return false;
  return input.checked || matchesInput(before, after, input.address);
}

function matchesInput(
  before: WorkbookSnapshot,
  after: WorkbookSnapshot,
  at: Address,
  step?: () => void
): boolean {
  const prior = sheetOf(before, at.sheet);
  const next = sheetOf(after, at.sheet);
  if (!prior || !next) return false;
  if ('row' in at) {
    if (!keepsFormulas(prior, next, at.row, step) || !keepsFormulas(next, prior, at.row, step))
      return false;
  } else {
    const point = parseCellRef(at.ref);
    if (!point) return false;
    for (const sheet of [prior, next]) {
      const cell = sheet.cells.get(cellKey(point.row, point.col));
      if (cell && cellMayHoldFormula(cell.el)) return false;
    }
  }
  return true;
}
