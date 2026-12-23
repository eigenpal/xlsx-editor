// The table that a table edit names (change `workbook-table-editing`, task 2.1). It reads the
// table index of the sheet (`workbook/table-index.ts`, task 1.1) and writes nothing.
//
// ECMA-376 Part 1, 18.5.1.2: `x:table/@displayName` (`ST_Xstring`) is the name that formulas
// and users use, and it is unique among the table names and defined names of the workbook.
// Names compare without case (18.17.2.5), so the selector does too. 18.5.1.2 also gives
// `@tableType` (`ST_TableType`, 18.18.78): only a `worksheet` table is a range of cells that
// the edits of 2.1 can change.
//
// A selector that names two tables, a table that the index records a problem for, or a table
// that shares a cell with another table is refused with `table-unverified`: an edit would act
// on an owner that is not certain. A sheet whose index could not read a table part refuses an
// unknown selector the same way, because the part that it could not read can be the one named.

import { xmlPartOf, type XlsxPackage } from '../package/package.ts';
import type { OpRejection } from '../store/ops.ts';
import { sheetTables, type SheetTables, type TableProblem } from '../workbook/table-index.ts';
import { sheetByName, workbookIndex } from '../workbook/workbook-index.ts';
import type { ResolvedTable, TableSelector } from './table-op-types.ts';

/**
 * The problems of the index after which a `x:tablePart` has no table in the list: the table
 * can exist and its range is not known.
 */
const UNLISTED: ReadonlySet<TableProblem['code']> = new Set<TableProblem['code']>([
  'missing-part',
  'duplicate-relationship-id',
  'external-target',
  'not-a-table-relationship',
  'wrong-content-type',
  'duplicate-table-part',
  'unreadable-part',
  'too-many-tables',
  'bad-table',
]);

/** The first problem of a sheet index after which a table part has no table in the list. */
export function unlistedTableProblem(tables: SheetTables): TableProblem | undefined {
  return tables.problems.find((p) => UNLISTED.has(p.code));
}

const fold = (s: string): string => s.toUpperCase();

/**
 * The table `selector` of the worksheet `sheet`: the one table whose `@displayName` equals it
 * without case. Never throws.
 */
export function resolveTable(
  pkg: XlsxPackage,
  sheet: string,
  selector: TableSelector
): ResolvedTable | OpRejection {
  if (typeof sheet !== 'string')
    return {
      code: 'bad-value',
      detail: 'the worksheet is named by a text',
      subject: typeof selector === 'string' ? selector : '',
    };
  if (typeof selector !== 'string')
    return { code: 'bad-value', detail: 'the table is named by a text', subject: sheet };
  const index = workbookIndex(pkg);
  const entry = index ? sheetByName(index, sheet) : undefined;
  const part = entry?.partName ? xmlPartOf(pkg, entry.partName) : undefined;
  if (!entry?.partName || entry.kind !== 'worksheet' || !part || part.root.kind !== 'worksheet')
    return {
      code: 'unknown-sheet',
      detail: `no worksheet named ${JSON.stringify(sheet)}`,
      subject: sheet,
    };
  const tables = sheetTables(pkg, entry.partName);
  const key = fold(selector);
  const found = tables.tables.filter((t) => fold(t.displayName) === key);
  if (found.length === 0) {
    const unlisted = unlistedTableProblem(tables);
    if (unlisted)
      return {
        code: 'table-unverified',
        detail: `${entry.name}: a table part is not read (${unlisted.code} ${unlisted.partName ?? unlisted.relId ?? ''})`,
        subject: selector,
      };
    return {
      code: 'table-unknown',
      detail: `${entry.name} has no table ${selector}`,
      subject: selector,
    };
  }
  if (found.length > 1)
    return {
      code: 'table-unverified',
      detail: `${entry.name}: ${found.length} tables are named ${selector}`,
      subject: selector,
    };
  const info = found[0]!;
  const problem = tables.problems.find(
    (p) => p.partName === info.partName || (p.relId !== undefined && p.relId === info.relId)
  );
  if (problem)
    return {
      code: 'table-unverified',
      detail: `${info.partName}: ${problem.code}`,
      subject: info.displayName,
    };
  if (info.overlaps)
    return {
      code: 'table-unverified',
      detail: `${info.partName}: the table shares a cell with another table`,
      subject: info.displayName,
    };
  if (info.tableType !== 'worksheet')
    return {
      code: 'table-unverified',
      detail: `${info.partName}: the table type is ${info.tableType}`,
      subject: info.displayName,
    };
  return { info, sheetName: entry.name, sheetPart: entry.partName };
}
