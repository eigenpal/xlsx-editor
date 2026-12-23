// The table facts of a snapshot: the table or the worksheet filter at the active cell, and the
// filters of the shown sheet that have criteria. The table index of the store (`sheetTables`) holds
// both, so a snapshot reads no row and no record of a table.
//
// Work: the index compares each table part of the sheet before it reuses a build. The editor needs
// that comparison once for a revision, not for each snapshot. It keeps the facts of the sheet that
// it read last with the package, which never changes. After a commit, the store names the parts that
// changed, and `carryTables` keeps the facts when none of them can hold a table fact. So a move of
// the active cell and an edit of a cell value compare no table part. Every other change reads the
// index again: a table part, a relationship part, the styles, the content types, or the workbook.
//
// ECMA-376 Part 1:
// - `x:table/@ref` (`CT_Table`, 18.5.1.2) is the range of a table, with its header and totals.
// - `x:autoFilter` (`CT_AutoFilter`, 18.3.1.2) belongs to a table, or to the worksheet.
// - `x:filterColumn` (`CT_FilterColumn`, 18.3.2.7) holds the criterion of one column. "If a column
//   in the AutoFilter range has no criteria specified, then there is no corresponding
//   filterColumn". So a filter is active when a filter column of it holds a criterion, also one
//   that the store cannot evaluate, and also one from the file.
//
// A filter with no criterion can still have hidden records: a clear keeps each row that was
// hidden when the workbook opened, because `x:row/@hidden` (`CT_Row`, 18.3.1.73) does not say why
// a row is hidden. The notice names such a table, and says the same of the worksheet filter, whose
// records are the rows below the first row of its range. The row index keeps the number of hidden rows in
// each subtree (`row-trie.ts`), so the check of a filter reads no record. The table dialog gives
// the counts (`table-dialog.ts`).

import type { GridPoint } from '../contracts/index.ts';
import { xmlPartOf, type XlsxPackage } from '../store/package/package.ts';
import { child } from '../store/package/query.ts';
import { resolveTable } from '../store/table-edit/resolve.ts';
import { rangeRef } from '../store/table-edit/table-xml.ts';
import { worksheetFilterListed } from '../store/table-edit/worksheet-filter.ts';
import {
  sheetTables,
  type FilterInfo,
  type SheetTables,
  type TableInfo,
  type TableRange,
} from '../store/workbook/table-index.ts';
import { hiddenRowsBetween, sheetIndex, type SheetIndex } from '../store/workbook/sheet-index.ts';
import { displayName, type EditorTranslate } from './cell-input.ts';

/**
 * The table that holds the active cell.
 *
 * @public
 */
export interface ActiveTable {
  /** `x:table/@displayName`. It comes from the file: show it as text only, through `displayName`. */
  readonly name: string;
  /** Whether the filter of the table has criteria, also criteria from the file. */
  readonly filtered: boolean;
  /**
   * Whether the store can name this table without doubt. False for an overlap with another table,
   * a name that two tables have, a table that is not a range of cells, or a table part with a
   * problem. The store then refuses each table op.
   */
  readonly verified: boolean;
}

/**
 * The worksheet filter whose range holds the active cell, when no table holds it.
 *
 * @public
 */
export interface ActiveWorksheetFilter {
  /** The range of the filter with its header row, such as `A1:D5`. */
  readonly range: string;
  /** Whether the filter has criteria, also criteria from the file. */
  readonly filtered: boolean;
  /**
   * Whether the list of tables and filters of the sheet gives no reason against a sort or a filter.
   * False for a range without records, an extension list, a range that meets a table, or a table
   * part that does not read.
   */
  readonly verified: boolean;
}

/**
 * The filters of the shown sheet that have criteria, and the filters with hidden records and no
 * criterion. A record of such a filter or table can be hidden.
 *
 * @public
 */
export interface FilterNotice {
  /** The display name of the first table whose filter has criteria, or an empty text. */
  readonly table: string;
  /** The number of tables whose filter has criteria. */
  readonly tables: number;
  /** Whether the worksheet filter (`x:worksheet/x:autoFilter`) has criteria. */
  readonly worksheet: boolean;
  /**
   * The display name of the first table with a filter, no criterion, and hidden records, or an
   * empty text.
   */
  readonly hiddenTable: string;
  /** The number of tables with a filter, no criterion, and hidden records. */
  readonly hiddenTables: number;
  /** Whether the worksheet filter has no criterion, and hidden records. */
  readonly hiddenWorksheet: boolean;
}

/** The table part of a snapshot. */
export interface TableState {
  readonly activeTable: ActiveTable | null;
  readonly activeWorksheetFilter: ActiveWorksheetFilter | null;
  readonly filterNotice: FilterNotice | null;
}

/** The table state with no sheet shown. */
export const NO_TABLE_STATE: TableState = Object.freeze({
  activeTable: null,
  activeWorksheetFilter: null,
  filterNotice: null,
});

const holds = ([top, left, bottom, right]: TableRange, at: GridPoint): boolean =>
  at.row >= top && at.row <= bottom && at.col >= left && at.col <= right;

/** Whether a filter column of `filter` holds a criterion. */
export const filterHasCriteria = (filter: FilterInfo | undefined): boolean =>
  filter?.columns.some((c) => c.criterion !== 'none') === true;

/** The notice of each row index, with its table index. Both are immutable. */
const notices = new WeakMap<
  SheetIndex,
  { readonly tables: SheetTables; readonly notice: FilterNotice | null }
>();

function noticeOf(sheet: SheetTables, rows: SheetIndex): FilterNotice | null {
  const kept = notices.get(rows);
  if (kept?.tables === sheet) return kept.notice;
  const active = sheet.tables.filter((t) => filterHasCriteria(t.filter));
  const worksheet = filterHasCriteria(sheet.filter);
  const hidden = sheet.tables.filter(
    (t) =>
      t.filter &&
      !filterHasCriteria(t.filter) &&
      t.dataRows &&
      hiddenRowsBetween(rows, ...t.dataRows) > 0
  );
  const range = sheet.filter?.range;
  const hiddenWorksheet =
    !worksheet && range !== undefined && hiddenRowsBetween(rows, range[0] + 1, range[2]) > 0;
  const notice =
    active.length > 0 || worksheet || hidden.length > 0 || hiddenWorksheet
      ? Object.freeze({
          table: active[0]?.displayName ?? '',
          tables: active.length,
          worksheet,
          hiddenTable: hidden[0]?.displayName ?? '',
          hiddenTables: hidden.length,
          hiddenWorksheet,
        })
      : null;
  notices.set(rows, { tables: sheet, notice });
  return notice;
}

/** The table facts of one worksheet, for the packages that share them. */
interface KnownTables {
  readonly partName: string;
  readonly list: SheetTables;
  /** Whether the store can name a table without doubt (`resolveTable`), once it was asked. */
  readonly verified: Map<TableInfo, boolean>;
}

/** The facts of the sheet that was read last, for each package. */
const known = new WeakMap<XlsxPackage, KnownTables>();

function tablesOf(pkg: XlsxPackage, partName: string): KnownTables {
  const kept = known.get(pkg);
  if (kept?.partName === partName) return kept;
  const read = { partName, list: sheetTables(pkg, partName), verified: new Map() };
  known.set(pkg, read);
  return read;
}

function isVerified(pkg: XlsxPackage, sheet: string, of: KnownTables, table: TableInfo): boolean {
  let verified = of.verified.get(table);
  if (verified === undefined) {
    verified = 'info' in resolveTable(pkg, sheet, table.displayName);
    of.verified.set(table, verified);
  }
  return verified;
}

/**
 * Whether the change of the part `name` keeps every table fact: the shared string table
 * (`x:sst`, `CT_Sst`, ECMA-376 Part 1, 18.4.9), or a worksheet with the same `x:tableParts`
 * (`CT_TableParts`, 18.3.1.95) and the same `x:autoFilter` element. A part that was added or removed
 * keeps none.
 */
function keepsTables(before: XlsxPackage, after: XlsxPackage, name: string): boolean {
  const old = before.parts.get(name);
  const now = after.parts.get(name);
  if (old?.kind !== 'xml' || now?.kind !== 'xml') return false;
  const [was, is] = [old.xml.root, now.xml.root];
  if (was.kind === 'sst') return is.kind === 'sst';
  return (
    was.kind === 'worksheet' &&
    is.kind === 'worksheet' &&
    child(was, 'x:tableParts') === child(is, 'x:tableParts') &&
    child(was, 'x:autoFilter') === child(is, 'x:autoFilter')
  );
}

/**
 * Keep the table facts of `before` for `after`, when no part of `parts` can change them. `parts` are
 * the parts that the commit between the two changed (`StoreChange.parts`). The work depends on
 * those parts, never on the tables of the sheet.
 */
export function carryTables(
  before: XlsxPackage,
  after: XlsxPackage,
  parts: readonly string[]
): void {
  const kept = known.get(before);
  if (kept && parts.every((name) => keepsTables(before, after, name))) known.set(after, kept);
}

/** The table state of the worksheet `partName`, named `sheet`, with the active cell `at`. */
export function tableState(
  pkg: XlsxPackage,
  sheet: string,
  partName: string,
  at: GridPoint
): TableState {
  const facts = tablesOf(pkg, partName);
  const { list } = facts;
  if (list.tables.length === 0 && !list.filter) return NO_TABLE_STATE;
  const part = xmlPartOf(pkg, partName);
  const table = list.tables.find((t) => holds(t.range, at));
  const range = list.filter?.range;
  return {
    activeTable: table
      ? {
          name: table.displayName,
          filtered: filterHasCriteria(table.filter),
          verified: isVerified(pkg, sheet, facts, table),
        }
      : null,
    activeWorksheetFilter:
      !table && range && holds(range, at)
        ? {
            range: rangeRef(range),
            filtered: filterHasCriteria(list.filter),
            verified: worksheetFilterListed(list),
          }
        : null,
    filterNotice: part ? noticeOf(list, sheetIndex(part)) : null,
  };
}

/** The full and the brief text of a filter notice. @internal */
export function filterNoticeText(
  notice: FilterNotice,
  t: EditorTranslate
): { readonly text: string; readonly brief: string } {
  const others = notice.tables - 1;
  const parts = [
    ...(notice.tables > 0 ? [t('status.filter.table', { table: displayName(notice.table) })] : []),
    ...(others > 0 ? [t('status.filter.more', { count: others })] : []),
    ...(notice.worksheet ? [t('status.filter.worksheet')] : []),
    ...(notice.hiddenTables > 0
      ? [t('status.filter.hidden', { table: displayName(notice.hiddenTable) })]
      : []),
    ...(notice.hiddenTables > 1
      ? [t('status.filter.hiddenMore', { count: notice.hiddenTables - 1 })]
      : []),
    ...(notice.hiddenWorksheet ? [t('status.filter.hiddenWorksheet')] : []),
  ];
  const active = notice.tables > 0 || notice.worksheet;
  return {
    text: parts.join(' '),
    brief: t(
      active
        ? 'status.filter.brief'
        : notice.hiddenTables > 0
          ? 'status.filter.hiddenBrief'
          : 'status.filter.hiddenWorksheetBrief'
    ),
  };
}
