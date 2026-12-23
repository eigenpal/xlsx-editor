/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The class of every store operation at the command boundary. The table is exhaustive over the
 * core `HistoryOp` names, so a new core operation fails the type check until someone classes it on
 * purpose. The boundary is an allowlist: only `accept` reaches the decoder of the operation.
 */
import type { HistoryOp, WorkbookOp } from '@xlsx-editor.dev/core/store';
import type { EditCommand } from './types';

export type OperationClass =
  /** A public user edit in the client subset. */
  | 'accept'
  /** A public user edit that the boundary does not take yet. */
  | 'unsupported'
  /** An inverse, derived or side-effect operation. Never a client operation (design 2.2). */
  | 'internal';

const CLASSES: { readonly [K in HistoryOp['op']]: OperationClass } = {
  setCellValue: 'accept',
  clearValues: 'accept',
  applyFormat: 'unsupported',
  clearFormats: 'unsupported',
  addSheet: 'unsupported',
  renameSheet: 'unsupported',
  deleteSheet: 'unsupported',
  moveSheet: 'unsupported',
  setColumnWidth: 'unsupported',
  setColumnWidths: 'unsupported',
  setRowHeight: 'unsupported',
  mergeCells: 'unsupported',
  unmergeCells: 'unsupported',
  setShowHeadings: 'unsupported',
  insertRows: 'unsupported',
  deleteRows: 'unsupported',
  insertColumns: 'unsupported',
  deleteColumns: 'unsupported',
  createTable: 'unsupported',
  resizeTable: 'unsupported',
  appendTableRows: 'unsupported',
  renameTable: 'unsupported',
  renameTableColumn: 'unsupported',
  convertTableToRange: 'unsupported',
  deleteTable: 'unsupported',
  sortTable: 'unsupported',
  setTableFilter: 'unsupported',
  clearTableFilter: 'unsupported',
  reapplyTableFilter: 'unsupported',
  showTableRows: 'unsupported',
  setWorksheetFilter: 'unsupported',
  clearWorksheetFilter: 'unsupported',
  reapplyWorksheetFilter: 'unsupported',
  showWorksheetFilterRows: 'unsupported',
  sortWorksheetFilter: 'unsupported',
  // Inverse operations: the store builds them for its own history.
  restoreRow: 'internal',
  restoreStyles: 'internal',
  restoreParts: 'internal',
  // Side effects of a formula edit, and derived writes.
  setFullCalcOnLoad: 'internal',
  dropCalcChain: 'internal',
  setDimension: 'internal',
  setCellFormatIndex: 'internal',
  setFittedRowHeights: 'internal',
};

const BY_NAME: ReadonlyMap<string, OperationClass> = new Map(Object.entries(CLASSES));

/** The class of an operation name from the input, or `undefined` for a name that is not a store operation. */
export function operationClass(name: string): OperationClass | undefined {
  return BY_NAME.get(name);
}

/** Every classed name. For tests. */
export function classedOperations(): readonly string[] {
  return [...BY_NAME.keys()];
}

/**
 * The operations of an edit as store operations. The same frozen objects: the type check proves
 * that every client operation is a store operation.
 */
export function storeOps(command: EditCommand): readonly WorkbookOp[] {
  return command.ops;
}
