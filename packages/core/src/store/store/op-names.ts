// The names of the ops that `applyOps` applies. An op arrives as data, so a caller outside the
// typed API can send a name that no op has. Without this list such an op reached the cell write
// at the end of `applyOp`, which wrote its `value` to its `ref` as a `setCellValue` would. Now
// `applyOps` refuses it with `unsupported-op` before any op of the transaction applies.
//
// The record below has one key for each op name of `HistoryOp`, and no other key: the type
// checker refuses a missing or an extra name, so a new op cannot be left out.

import type { HistoryOp, OpRejection } from './ops.ts';

/** Each op name, and whether only undo and redo apply it (an inverse op). */
const OP_NAMES: { readonly [K in HistoryOp['op']]: 'op' | 'inverse' } = {
  setCellValue: 'op',
  setFullCalcOnLoad: 'op',
  dropCalcChain: 'op',
  setDimension: 'op',
  clearValues: 'op',
  applyFormat: 'op',
  clearFormats: 'op',
  setCellFormatIndex: 'op',
  insertRows: 'op',
  deleteRows: 'op',
  insertColumns: 'op',
  deleteColumns: 'op',
  addSheet: 'op',
  renameSheet: 'op',
  deleteSheet: 'op',
  moveSheet: 'op',
  setColumnWidth: 'op',
  setRowHeight: 'op',
  mergeCells: 'op',
  unmergeCells: 'op',
  setColumnWidths: 'op',
  setFittedRowHeights: 'op',
  setShowHeadings: 'op',
  createTable: 'op',
  resizeTable: 'op',
  appendTableRows: 'op',
  renameTable: 'op',
  renameTableColumn: 'op',
  convertTableToRange: 'op',
  deleteTable: 'op',
  sortTable: 'op',
  setTableFilter: 'op',
  clearTableFilter: 'op',
  reapplyTableFilter: 'op',
  showTableRows: 'op',
  setWorksheetFilter: 'op',
  clearWorksheetFilter: 'op',
  reapplyWorksheetFilter: 'op',
  showWorksheetFilterRows: 'op',
  sortWorksheetFilter: 'op',
  restoreRow: 'inverse',
  restoreStyles: 'inverse',
  restoreParts: 'inverse',
};

/**
 * Why `applyOps` refuses an op of a transaction before any op applies: a name that no op has
 * (`unsupported-op`), or an inverse op, which only undo and redo apply (`bad-value`). Undefined
 * for a typed op. Undo and redo apply the inverse ops that the store made, so they skip this.
 */
export function opNameRejection(op: { readonly op: unknown }): OpRejection | undefined {
  const name = op.op;
  const kind = typeof name === 'string' && Object.hasOwn(OP_NAMES, name) ? name : undefined;
  if (kind === undefined)
    return {
      code: 'unsupported-op',
      detail: `${JSON.stringify(typeof name === 'string' ? name : String(name)).slice(0, 80)} is not an op`,
    };
  if (OP_NAMES[kind as HistoryOp['op']] === 'inverse')
    return {
      code: 'bad-value',
      detail: `${kind} is an inverse op, which only undo and redo apply`,
    };
  return undefined;
}
