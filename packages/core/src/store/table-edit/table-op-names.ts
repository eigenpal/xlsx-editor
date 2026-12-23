// The names of the table ops (`table-op-types.ts`), for the dispatch of `applyOp` and the sheet
// protection. The record has one key for each table op name and no other, so the type checker
// refuses a missing or an extra name.

import type { TableOp, TableOpName } from './table-op-types.ts';

const TABLE_OPS: { readonly [K in TableOpName]: true } = {
  createTable: true,
  resizeTable: true,
  appendTableRows: true,
  renameTable: true,
  renameTableColumn: true,
  convertTableToRange: true,
  deleteTable: true,
  sortTable: true,
  setTableFilter: true,
  clearTableFilter: true,
  reapplyTableFilter: true,
  showTableRows: true,
};

/** Whether an op is a table op. */
export const isTableOp = (op: { readonly op: string }): op is TableOp =>
  Object.hasOwn(TABLE_OPS, op.op);
