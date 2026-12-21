// The checks of the table ops, collected from their modules (change `workbook-table-editing`,
// task 2.1; `table-op-types.ts`, `TableChecks`). The ops and the guard read them through
// `tableChecks()`.

import { resolveTable } from './resolve.ts';
import { tableNameRejection } from './validate-name.ts';
import { emptyRowsRejection, tableRangeRejection } from './validate-range.ts';
import { headerEditRejection, headerNames } from './validate-headers.ts';
import { tableReferenceRejection } from './references.ts';
import type { TableChecks } from './table-op-types.ts';

declare const __XLSX_SHIPPING__: true | undefined; // `true` in the package build

const TABLE_CHECKS: TableChecks = Object.freeze({
  resolveTable,
  tableNameRejection,
  tableRangeRejection,
  emptyRowsRejection,
  headerNames,
  headerEditRejection,
  tableReferenceRejection,
});

let active: TableChecks = TABLE_CHECKS;

/** The checks that the table ops and the table guard use. */
export const tableChecks = (): TableChecks => active;

/**
 * @internal Makes the store use `checks` until the next call; no argument restores the checks
 * of this build. For tests only: the package build makes it do nothing. Not on any entry.
 */
export function tableChecksTestHook(checks?: TableChecks): void {
  if (typeof __XLSX_SHIPPING__ === 'undefined') active = checks ?? TABLE_CHECKS;
}
