// The list that the table dialog (`table-dialog.ts`) sorts and filters: the table at the active
// cell, or the worksheet filter whose range holds the active cell and no table. It gives the
// columns of the list, one read of a column with its reasons, and the typed ops of each action.
//
// ECMA-376 Part 1:
// - A table (`x:table`, `CT_Table`, 18.5.1.2) names its columns by `x:tableColumn/@id`.
// - A worksheet filter (`x:worksheet/x:autoFilter`, `CT_AutoFilter`, 18.3.1.2) names a column by
//   its place in the range (`x:filterColumn/@colId`, `CT_FilterColumn`, 18.3.2.7). The first row of
//   the range holds the column names: a cell with no text gives the column letters. A record below
//   the range is not in the list, so the dialog names the row under it when that row holds a cell.
// - A sort of a worksheet filter writes no `x:sortState` (`CT_SortState`, 18.3.1.92), and the store
//   refuses it while the filter has criteria or holds a sort state. A table keeps its order in the
//   sort state, and the store refuses its sort while the filter has criteria. The dialog gives
//   these reasons before a press.
//
// A row with a height of 0 (`x:row/@ht`, `CT_Row`, 18.3.1.73) does not show, and no action on the
// list changes a height. So both kinds of list name these records, also when a hidden flag is on
// the row too.
//
// A worksheet filter can name every column of the grid. The list has the columns up to the last
// one that holds a cell, that has a criterion, or that holds the active cell.

import {
  child,
  cellKey,
  sheetIndex,
  xmlPartOf,
  type TableFilterItem,
  type TableFilterItems,
  type WorkbookDocumentStore,
  type WorkbookOp,
  type XlsxPackage,
} from '../store/index.ts';
import { columnLetters } from '../store/cell-ref.ts';
import { rowsBetween } from '../store/workbook/sheet-index.ts';
import { MAX_FILTER_ITEMS, MAX_FILTER_PAGE } from '../store/table-edit/filter.ts';
import { zeroHeights } from '../store/table-edit/record-height.ts';
import { rangeRef } from '../store/table-edit/table-xml.ts';
import {
  sheetTables,
  type FilterInfo,
  type TableInfo,
  type TableRange,
} from '../store/workbook/table-index.ts';
import type { GridPoint } from '../contracts/index.ts';
import { cellValue } from '../cascade/index.ts';
import type { EditTarget } from './editing-host.ts';
import { hiddenLinesOf, sheetFacts } from './sheet-facts.ts';
import { filterHasCriteria } from './table-feedback.ts';

/** The row ranges that a question lists. */
const SHOWN_RANGES = 8;
/** The rows that the search for the first shown record passes. */
const MAX_PASSED_ROWS = 131_072;

/** One column of a list. */
export interface ListColumn {
  /** `x:tableColumn/@id` of a table, or the zero-based place in the range of a worksheet filter. */
  readonly id: number;
  /** The sheet column. */
  readonly col: number;
  /** The name of the column. It is empty when the header of a worksheet filter holds no text. */
  readonly name: string;
  /** The column letters, for a worksheet filter: with no name, or with a name used twice. */
  readonly letters?: string;
}

/** The table or the worksheet filter of a dialog. Its names come from the file. */
export interface FilteredList {
  readonly kind: 'table' | 'worksheet';
  /** The part that holds the filter. It identifies the list. */
  readonly partName: string;
  /** The display name of the table, or the sheet and the range, such as `Bank!A1:D5`. */
  readonly name: string;
  readonly range: TableRange;
  readonly dataRows: readonly [number, number] | undefined;
  readonly columns: readonly ListColumn[];
  readonly filter: FilterInfo | undefined;
  /** The zero-based row under the range that holds a cell in its columns. */
  readonly below?: number;
  /** Whether the zero-based row has a height of 0, whatever its hidden flag. */
  readonly flatRow: (row: number) => boolean;
  /**
   * The blank records with no stored row, when the default height of the sheet is 0. They do not
   * show, and no reader of the store lists them.
   */
  readonly flatRest: number;
}

/** Why the column takes no values filter. `cell` is the first cell that stops it. */
export interface FilterProblem {
  readonly kind: 'noFilter' | 'tooLarge' | 'unread' | 'formula' | 'nontext' | 'otherColumn';
  readonly cell?: string;
}

/** Why the list is not sorted by the column. */
export interface SortProblem {
  readonly kind: 'formula' | 'filtered' | 'sortState' | 'unread';
  readonly cell?: string;
}

/** The hidden records of a list. */
interface HiddenRecords {
  /** Whether each criterion of the list evaluates. */
  readonly evaluates: boolean;
  /** The records with a hidden row. */
  readonly hidden: number;
  /** The hidden records that were hidden when the workbook opened. */
  readonly stored: number;
  /** Those records that pass each criterion of the list now. */
  readonly unexplained: number;
  /** The first ranges of those records, as 1-based sheet rows, and the rows that they hold. */
  readonly storedRanges: readonly (readonly [number, number])[];
  readonly storedListed: number;
  /** The records whose row has no hidden flag and a height of 0. */
  readonly flat: number;
  /** The first ranges of those records, and the rows that they hold. */
  readonly flatRanges: readonly (readonly [number, number])[];
  readonly flatListed: number;
  /**
   * The records that do not show and have a height of 0, also the ones with a hidden flag. No
   * action on the list shows them.
   */
  readonly heightless: number;
  /** The first ranges of the ones with a hidden flag, and the rows that they hold. */
  readonly flatHiddenRanges: readonly (readonly [number, number])[];
  readonly flatHiddenListed: number;
  /** The first ranges of every record that does not show, for the question before a sort. */
  readonly unseenRanges: readonly (readonly [number, number])[];
  readonly unseenListed: number;
  /** Whether the worksheet filter holds a sort state. */
  readonly sortState: boolean;
}

/** What one read of the list and the column gives. */
export interface ListFacts extends HiddenRecords {
  readonly source: FilteredList;
  readonly column: number;
  readonly list: TableFilterItems | null;
  /** Every distinct text of the column, at most `MAX_FILTER_ITEMS`. */
  readonly items: readonly TableFilterItem[];
  readonly filterProblem: FilterProblem | null;
  readonly sortProblem: SortProblem | null;
  /** The first cell with text in a column that holds more numbers than texts. */
  readonly textCell: string | null;
  readonly records: number;
  /** The id of each column with a criterion. */
  readonly filtered: ReadonlySet<number>;
}

const holds = ([top, left, bottom, right]: TableRange, { row, col }: GridPoint): boolean =>
  row >= top && row <= bottom && col >= left && col <= right;

type Owner =
  | { readonly table: TableInfo }
  | {
      readonly table?: undefined;
      readonly part: string;
      readonly filter: FilterInfo;
      readonly range: TableRange;
    };

/** The table, or else the worksheet filter, that holds the active cell of `target`. */
function ownerAt(target: EditTarget): Owner | undefined {
  const part = target.entry.partName;
  if (part === undefined) return undefined;
  const { active } = target.selection;
  const { tables, filter } = sheetTables(target.pkg, part);
  const table = tables.find((t) => holds(t.range, active));
  if (table) return { table };
  const range = filter?.range;
  return filter && range && holds(range, active) ? { part, filter, range } : undefined;
}

/** The part that holds the filter of the list at the active cell. It reads no cell. */
export function listPartAt(target: EditTarget): string | undefined {
  const owner = ownerAt(target);
  return owner && (owner.table ? owner.table.partName : owner.part);
}

/** The list at the active cell of `target`. */
export function listAt(target: EditTarget): FilteredList | undefined {
  const owner = ownerAt(target);
  const xml = xmlPartOf(target.pkg, target.entry.partName);
  if (!owner || !xml) return undefined;
  const cells = sheetIndex(xml);
  const zero = zeroHeights(cells.root);
  const flatRow = (row: number) => zero(cells.rows.get(row));
  const flatRest = (rows: FilteredList['dataRows']) =>
    rows && zero(undefined)
      ? rows[1] - rows[0] + 1 - [...(rowsBetween(cells, ...rows) ?? [])].length
      : 0;
  if (owner.table) {
    const { partName, displayName, range, dataRows, columns, filter } = owner.table;
    return {
      kind: 'table',
      partName,
      name: displayName,
      range,
      dataRows,
      columns: columns.map((c) => ({ id: c.id ?? 0, col: c.col, name: c.name })),
      filter,
      flatRow,
      flatRest: flatRest(dataRows),
    };
  }
  const { part, filter, range } = owner;
  const [top, left, bottom, right] = range;
  const facts = sheetFacts(cells);
  let last = Math.max(facts.lastCol, target.selection.active.col);
  for (const c of filter.columns)
    if (c.criterion !== 'none') last = Math.max(last, left + (c.colId ?? 0));
  last = Math.min(right, last);
  const named: { readonly col: number; readonly name: string }[] = [];
  const uses = new Map<string, number>();
  for (let col = left; col <= last; col++) {
    const el = cells.cells.get(cellKey(top, col))?.el;
    // The stored result of a formula can be out of date, so it is no name.
    const value =
      el && !child(el, 'x:f') ? cellValue(target.pkg, target.index, el, false).value : undefined;
    const name = value?.kind === 'string' && value.text.trim() !== '' ? value.text : '';
    named.push({ col, name });
    uses.set(name, (uses.get(name) ?? 0) + 1);
  }
  const next = facts.row(bottom + 1).next(left);
  const dataRows = bottom > top ? ([top + 1, bottom] as const) : undefined;
  return {
    kind: 'worksheet',
    partName: part,
    name: `${target.entry.name}!${rangeRef(range)}`,
    range,
    dataRows,
    columns: named.map(({ col, name }) => ({
      id: col - left,
      col,
      name,
      ...(name === '' || uses.get(name)! > 1 ? { letters: columnLetters(col + 1) } : {}),
    })),
    filter,
    ...(next !== undefined && next <= right ? { below: bottom + 1 } : {}),
    flatRow,
    flatRest: flatRest(dataRows),
  };
}

/** The first ranges of a list of ascending rows. The count of the other rows stays exact. */
class RowRanges {
  readonly ranges: [number, number][] = [];
  total = 0;
  listed = 0;
  add(row: number): void {
    this.total += 1;
    // A cut list stops at its last range.
    if (this.listed + 1 !== this.total) return;
    const last = this.ranges.at(-1);
    if (last && last[1] === row) last[1] = row + 1;
    else if (this.ranges.length < SHOWN_RANGES) this.ranges.push([row + 1, row + 1]);
    else return;
    this.listed += 1;
  }
}

/** One page of the records that do not show, in one form for both kinds of list. */
function hiddenPage(store: WorkbookDocumentStore, sheet: string, l: FilteredList, offset: number) {
  const at = { sheet, offset, limit: MAX_FILTER_PAGE };
  if (l.kind === 'worksheet') return store.worksheetRowVisibility(at);
  const page = store.tableRowVisibility({ ...at, table: l.name });
  if (!page.ok) return page;
  const rows = page.value.rows.map((r) => ({ ...r, reason: r.reason.kind }));
  return { ok: true, value: { ...page.value, sortState: false, rows } } as const;
}

/** The hidden records of a list, read in pages of the store. */
function hiddenRecords(
  store: WorkbookDocumentStore,
  sheet: string,
  source: FilteredList
): HiddenRecords | null {
  let total = 0;
  let unexplained = 0;
  let evaluates = true;
  let sortState = false;
  const stored = new RowRanges();
  const unseen = new RowRanges();
  const flat = new RowRanges();
  const flatHidden = new RowRanges();
  for (let offset = 0; offset <= total; offset += MAX_FILTER_PAGE) {
    const page = hiddenPage(store, sheet, source, offset);
    if (!page.ok) return null;
    ({ total, evaluates, sortState } = page.value);
    for (const { row, reason, failing, undecided } of page.value.rows) {
      unseen.add(row);
      if (reason === 'height') flat.add(row);
      else if (source.flatRow(row)) flatHidden.add(row);
      if (reason !== 'stored') continue;
      stored.add(row);
      if (failing.length === 0 && undecided.length === 0) unexplained += 1;
    }
    if (offset + MAX_FILTER_PAGE >= total) break;
  }
  return {
    evaluates,
    hidden: total - flat.total,
    stored: stored.total,
    unexplained,
    storedRanges: stored.ranges,
    storedListed: stored.listed,
    flat: flat.total,
    flatRanges: flat.ranges,
    flatListed: flat.listed,
    heightless: flat.total + flatHidden.total,
    flatHiddenRanges: flatHidden.ranges,
    flatHiddenListed: flatHidden.listed,
    unseenRanges: unseen.ranges,
    unseenListed: unseen.listed,
    sortState,
  };
}

const NO_ROWS: HiddenRecords = {
  evaluates: false,
  hidden: 0,
  stored: 0,
  unexplained: 0,
  storedRanges: [],
  storedListed: 0,
  flat: 0,
  flatRanges: [],
  flatListed: 0,
  heightless: 0,
  flatHiddenRanges: [],
  flatHiddenListed: 0,
  unseenRanges: [],
  unseenListed: 0,
  sortState: false,
};

/** The id of each column of the list with a criterion. */
function filteredColumns({ kind, columns, filter }: FilteredList): ReadonlySet<number> {
  const filtered = new Set<number>();
  for (const c of filter?.columns ?? []) {
    if (c.criterion === 'none') continue;
    const id = kind === 'worksheet' ? c.colId : columns[c.colId ?? -1]?.id;
    if (id !== undefined) filtered.add(id);
  }
  return filtered;
}

/** Read the column `column` of the list `source`. */
export function readList(target: EditTarget, source: FilteredList, column: number): ListFacts {
  const { store } = target;
  const sheet = target.entry.name;
  const { dataRows, filter } = source;
  const list = source.kind === 'worksheet';
  const base = {
    source,
    column,
    records: dataRows ? dataRows[1] - dataRows[0] + 1 : 0,
    filtered: filteredColumns(source),
  };
  if (!filter)
    return {
      ...base,
      ...NO_ROWS,
      list: null,
      items: [],
      filterProblem: { kind: 'noFilter' },
      sortProblem: null,
      textCell: null,
    };
  const items: TableFilterItem[] = [];
  let values: TableFilterItems | null = null;
  let filterProblem: FilterProblem | null = null;
  for (let offset = 0; offset < MAX_FILTER_ITEMS; offset += MAX_FILTER_PAGE) {
    const at = { sheet, offset, limit: MAX_FILTER_PAGE };
    const page = list
      ? store.worksheetFilterItems({ ...at, colId: column })
      : store.tableFilterItems({ ...at, table: source.name, column });
    if (!page.ok) {
      const tooLarge = page.rejection.code === 'range-too-large';
      filterProblem = { kind: tooLarge ? 'tooLarge' : 'unread' };
      break;
    }
    values ??= { ...page.value, items: [] };
    for (const item of page.value.items) items.push(item);
    if (items.length >= page.value.total) break;
  }
  const rows = hiddenRecords(store, sheet, source);
  const cell = (first: string | undefined) => (first === undefined ? {} : { cell: first });
  const stale = values && values.stale.count > 0 ? values.stale : null;
  if (stale) filterProblem = { kind: 'formula', ...cell(stale.first) };
  else if (values && values.other.count > 0)
    filterProblem = { kind: 'nontext', ...cell(values.other.first) };
  else if (values && rows && !rows.evaluates && values.criterion !== 'unsupported')
    filterProblem = { kind: 'otherColumn' };
  let sortProblem: SortProblem | null = stale ? { kind: 'formula', ...cell(stale.first) } : null;
  // The state of the whole list comes before a cell of one column.
  if (list) {
    if (!rows) sortProblem = { kind: 'unread' };
    else if (rows.sortState) sortProblem = { kind: 'sortState' };
    else if (filterHasCriteria(filter)) sortProblem = { kind: 'filtered' };
  } else if (filterHasCriteria(filter)) {
    // A clear of the filter does not help a column that no sort can use.
    sortProblem ??= { kind: 'filtered' };
  }
  const mixed = values !== null && values.other.count > values.text.count;
  return {
    ...base,
    list: values,
    items,
    filterProblem,
    sortProblem,
    textCell: (mixed ? values?.text.first : undefined) ?? null,
    ...(rows ?? NO_ROWS),
  };
}

/** The typed ops of the actions on a list of the worksheet `sheet`. */
export interface ListOps {
  /** With `moveHidden`, a worksheet list also moves the records that do not show. */
  sort(column: number, descending: boolean, moveHidden: boolean): WorkbookOp;
  set(column: number, values: readonly string[], blank: boolean): WorkbookOp;
  /** Remove the criterion of `column`, or every criterion. */
  clear(column?: number): WorkbookOp;
  reapply(): WorkbookOp;
  show(): WorkbookOp;
}

export function listOps(sheet: string, { kind, name }: FilteredList): ListOps {
  if (kind === 'worksheet')
    return {
      sort: (colId, descending, moveHidden) => ({
        op: 'sortWorksheetFilter',
        sheet,
        keys: [{ colId, descending }],
        ...(moveHidden ? { confirm: 'move-hidden-rows' } : {}),
      }),
      set: (colId, values, blank) => ({ op: 'setWorksheetFilter', sheet, colId, values, blank }),
      clear: (colId) => ({
        op: 'clearWorksheetFilter',
        sheet,
        ...(colId === undefined ? {} : { colId }),
      }),
      reapply: () => ({ op: 'reapplyWorksheetFilter', sheet }),
      show: () => ({ op: 'showWorksheetFilterRows', sheet, confirm: 'show-hidden-rows' }),
    };
  const at = { sheet, table: name };
  return {
    sort: (column, descending) => ({ op: 'sortTable', ...at, keys: [{ column, descending }] }),
    set: (column, values, blank) => ({ op: 'setTableFilter', ...at, column, values, blank }),
    clear: (column) => ({
      op: 'clearTableFilter',
      ...at,
      ...(column === undefined ? {} : { column }),
    }),
    reapply: () => ({ op: 'reapplyTableFilter', ...at }),
    show: () => ({ op: 'showTableRows', ...at, confirm: 'show-hidden-rows' }),
  };
}

/**
 * The cell that is active after an action, in the workbook `after` it. A table takes the header
 * cell of the column, which the store protects from direct edits. The header of a worksheet filter
 * has no such protection, so the next key would replace a column name: the active cell stays when
 * its row shows, and else moves to the first record that shows. With no such record, the header
 * takes it.
 */
export function cellAfter(
  after: XlsxPackage,
  sheetPart: string | undefined,
  source: FilteredList,
  column: number,
  active: GridPoint
): GridPoint {
  const [top, left] = source.range;
  if (source.kind === 'table')
    return { row: top, col: source.columns.find((c) => c.id === column)?.col ?? left };
  const { row: hides } = hiddenLinesOf(after, sheetPart);
  if (!hides(active.row)) return active;
  const [first, last] = source.dataRows ?? [top, top - 1];
  for (let row = first; row <= Math.min(last, first + MAX_PASSED_ROWS); row++)
    if (!hides(row)) return { row, col: active.col };
  return { row: top, col: active.col };
}
