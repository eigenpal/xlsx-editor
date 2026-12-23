// The filter of a table (change `workbook-table-editing`, task 2.3): the ops `setTableFilter`,
// `clearTableFilter`, `reapplyTableFilter` and `showTableRows`, the guard of a resize and an append, and two
// readers: the distinct values of a column, and the reason of each row that does not show.
//
// ECMA-376 Part 1: the filter of a table is its `x:autoFilter` (`CT_AutoFilter`, 18.3.1.2) over
// the header and data rows of `x:table/@ref` (`CT_Table`, 18.5.1.2). An op writes one
// `x:filterColumn` (`CT_FilterColumn`, 18.3.2.7) with an `x:filters` criterion (`CT_Filters`,
// 18.3.2.8, of `x:filter`, `CT_Filter`, 18.3.2.6), or removes one, and changes nothing else of
// the table part: `x:sortState` (`CT_SortState`, 18.3.1.92) and every other child stay as they
// are (`filter-criteria.ts` says which criteria evaluate). Then it sets `x:row/@hidden`
// (`CT_Row`, 18.3.1.73) of the data rows, in the same transaction:
// - a row that fails a criterion of the table is hidden;
// - a row that was hidden when the workbook opened stays hidden (`filter-baseline.ts`): the flag
//   does not say why, and a criterion cannot disprove a manual hide;
// - a row that was hidden by this table filter in this store can be shown again.
// So a clear shows only the rows that a filter of the session hid, and never a row whose reason
// is not known. Only `showTableRows` shows such rows, all of them, after a confirmation
// (`filter-show.ts`). A clear that leaves no criterion reads no key and hides no row, so it applies
// next to another filter of the same rows, or a worksheet filter that does not read: the store
// gives its mark only to a row that this filter alone hid.
//
// `x:sheetPr/@filterMode` (`CT_SheetPr`, 18.3.1.82) is set with a criterion. A clear restores
// a flag that a filter op of this store set. It removes a flag of the file only when the criteria
// that it clears are the only known reason for the flag (`filter-scope.ts`).
//
// Visibility changes the result of a formula that skips hidden rows, so an op that changes a row
// counts as a value edit: the store then sets `x:calcPr/@fullCalcOnLoad` (18.2.2) when the
// workbook has a formula.
//
// The ops refuse, before any write: a table without one header row or without an `x:autoFilter`
// over its header and data rows; more than `MAX_FILTER_RECORDS` records; a criterion of the table
// that does not evaluate; a cell of a filtered column with a formula (a stale key), a value that
// does not read, or a stored value other than text; another table of the sheet with criteria on
// the same rows; a filter column with content that a write would drop. A protected sheet refuses
// every table op (`store/sheet-protection.ts`, `locked`), whatever `x:sheetProtection/@autoFilter`
// (18.3.1.85) allows. The readers change nothing, so they also read a protected sheet.

import { formatCellRef } from '../cell-ref.ts';
import { equivalentPartName, xmlPartOf, type XlsxPackage } from '../package/package.ts';
import { attr, child } from '../package/query.ts';
import type { Element, Node, XmlPart } from '../package/tree.ts';
import { isBareRow, withSheetData } from '../store/cells.ts';
import type { OpRejection, OpResult } from '../store/ops.ts';
import { IdSource, plainAttr, smlElement, withAttr } from '../store/tree-edit.ts';
import {
  hidesRows,
  onlyAutoFilters,
  otherFilters,
  sharedFilter,
  withFilterMode,
  withoutFilterMode,
  type OtherFilters,
} from './filter-scope.ts';
import { readBoolean } from '../workbook/table-definition.ts';
import { sheetTables, type TableInfo } from '../workbook/table-index.ts';
import {
  cellKey,
  rowsBetween,
  sheetIndex,
  type RowRecord,
  type SheetIndex,
} from '../workbook/sheet-index.ts';
import { workbookIndex } from '../workbook/workbook-index.ts';
import type { FilterBaseline } from './filter-baseline.ts';
import {
  filterKey,
  foldText,
  isKeyProblem,
  passes,
  type ColumnCriterion,
  type FilterKey,
} from './filter-criteria.ts';
import {
  MAX_FILTER_UNITS,
  criteriaOf,
  filterElementOf,
  hasCriteria,
  valuesOf,
  withValues,
  withoutCriteria,
} from './filter-element.ts';
import { ShowableRecords, cellIn, shownRows } from './filter-show.ts';
import { tablePartsAmbiguity } from './list-children.ts';
import { isHiddenRow, zeroHeights } from './record-height.ts';
import { resolveTable } from './resolve.ts';
import { keyContext, type KeyContext } from './sort-keys.ts';
import { countTableEdit } from './table-edit-work.ts';
import { partsResult, tableTree, xmlPart } from './table-package.ts';
import type { FilterSubject, ResolvedTable, TableOp } from './table-op-types.ts';

declare const __XLSX_SHIPPING__: true | undefined;

/** The most records that one filter op or reader evaluates. */
export const MAX_FILTER_RECORDS = 100_000;
const MAX_FILTER_KEYS = 250_000;
const MAX_OUTPUT_ROWS = 16_384;
/** The most distinct values of one column that the distinct list reads. */
export const MAX_FILTER_ITEMS = 10_000;
/** The most items or rows in one page of a reader. */
export const MAX_FILTER_PAGE = 1_000;

/** The filter ops among the table ops. */
export type FilterOp = Extract<
  TableOp,
  { op: 'setTableFilter' | 'clearTableFilter' | 'reapplyTableFilter' | 'showTableRows' }
>;

const no = (code: OpRejection['code'], subject: string, detail: string): OpRejection => ({
  code,
  subject,
  detail,
});
const isRejection = (r: unknown): r is OpRejection =>
  typeof r === 'object' && r !== null && 'code' in r && 'detail' in r;

/** The data rows and the columns of a filter. `bottom < top` when the table has no data rows. */
export interface Scope {
  readonly top: number;
  readonly bottom: number;
  readonly left: number;
  readonly right: number;
}

/** The scope of the filter of `info`, or why the table has no filter that an op can use. */
function scopeOf(info: TableInfo): Scope | OpRejection {
  const name = info.displayName;
  const [r0, c0, r2, c2] = info.range;
  if (info.headerRowCount !== 1)
    return no('table-unverified', name, 'a table filter needs a header row of one row');
  const filter = info.filter?.range;
  if (!info.filter) return no('table-unverified', name, 'the table has no filter (autoFilter)');
  const last = info.totalsRows ? info.totalsRows[0] - 1 : r2;
  if (!filter || filter[0] !== r0 || filter[1] !== c0 || filter[2] !== last || filter[3] !== c2)
    return no(
      'table-unverified',
      name,
      'the filter range of the table is not its header and data rows'
    );
  if (info.columns.length !== c2 - c0 + 1)
    return no(
      'table-unverified',
      name,
      'the table has a column count other than the width of its range'
    );
  const scope: Scope = info.dataRows
    ? { top: info.dataRows[0], bottom: info.dataRows[1], left: c0, right: c2 }
    : { top: r0 + 1, bottom: r0, left: c0, right: c2 };
  if (scope.bottom - scope.top + 1 > MAX_FILTER_RECORDS)
    return no(
      'range-too-large',
      name,
      `a table filter reads at most ${MAX_FILTER_RECORDS} records`
    );
  return scope;
}

/** The key of the table part of `t` in the package. */
const partKey = (pkg: XlsxPackage, t: ResolvedTable) =>
  equivalentPartName(pkg, t.info.partName) ?? t.info.partName;

/** Why the worksheet of `t` cannot be read exactly: a wrapped table list, or an index problem. */
function sheetBlocker(part: XmlPart | undefined, t: ResolvedTable): OpRejection | undefined {
  if (!part) return no('table-unverified', t.sheetName, 'the worksheet cannot be read');
  const why = tablePartsAmbiguity(part.root);
  if (why) return no('table-unverified', t.sheetName, `${t.sheetPart}: ${why}`);
  const problem = sheetIndex(part).problems[0];
  return problem
    ? no('invalid-sheet', t.sheetName, `${t.sheetName}: ${problem.code} at ${problem.at ?? '?'}`)
    : undefined;
}

/** The column of the table with `@id` `column`: its offset (`@colId`) and its sheet column. */
function columnOf(t: ResolvedTable, column: unknown) {
  const name = t.info.displayName;
  if (!Number.isInteger(column))
    return no('bad-value', name, 'the column is the id of a table column');
  const at = t.info.columns.findIndex((c) => c.id === column);
  if (at < 0) return no('table-unknown', `${name}[#${String(column)}]`, 'no column has that id');
  return { colId: at, info: t.info.columns[at]! };
}

/** One values criterion of a filter: its sheet column and the `@id` of its table column. */
export interface Evaluable {
  readonly col: number;
  readonly id: number;
  readonly c: Extract<ColumnCriterion, { kind: 'values' }>;
}

/** The values criteria of a filter, or the first criterion that does not evaluate. */
export function evaluable(
  t: FilterSubject,
  scope: Scope,
  criteria: ReadonlyMap<number, ColumnCriterion>
): Evaluable[] | OpRejection {
  const out: Evaluable[] = [];
  for (const [colId, c] of criteria) {
    if (c.kind === 'none') continue;
    const info = t.info.columns[colId];
    const subject = `${t.info.displayName}[${info?.name ?? `#${colId}`}]`;
    if (c.kind === 'unsupported')
      return no(
        'table-unverified',
        subject,
        `the filter of the column does not evaluate: ${c.detail}`
      );
    if (!info || info.id === undefined)
      return no(
        'table-unverified',
        subject,
        'the filter names a column that the table does not have'
      );
    out.push({ col: scope.left + colId, id: info.id, c });
  }
  return out;
}

/** The filter key of a cell of a filtered column, or a refusal that names the cell. */
function keyAt(
  cells: SheetIndex,
  t: FilterSubject,
  row: number,
  col: number,
  ctx: KeyContext
): FilterKey | OpRejection {
  if (typeof __XLSX_SHIPPING__ === 'undefined') countTableEdit('filterKeyCells');
  const k = filterKey(cells.cells.get(cellKey(row, col))?.el, ctx);
  const subject = `${t.sheetName}!${formatCellRef({ row, col })}`;
  if (isKeyProblem(k)) return no('table-unverified', subject, k.detail);
  if (k.kind === 'other')
    return no(
      'table-unverified',
      subject,
      'the cell holds a number, a date, a boolean or an error; a values filter compares text, and the store does not render the number format of the cell'
    );
  return k;
}

/**
 * Changed data rows. A true value hides a row. A false value shows it.
 * Check every key before writing, even when a previous criterion hides the row.
 */
function visibilityChanges(
  pkg: XlsxPackage,
  t: FilterSubject,
  scope: Scope,
  cells: SheetIndex,
  criteria: readonly Evaluable[],
  baseline: FilterBaseline | undefined
): Map<number, boolean> | OpRejection {
  const changes = new Map<number, boolean>();
  if (scope.bottom < scope.top) return changes;
  const index = workbookIndex(pkg);
  if (!index) return no('table-unverified', t.sheetName, 'the workbook does not read');
  const ctx = keyContext(pkg, index);
  let budget = MAX_FILTER_UNITS,
    visits = MAX_FILTER_KEYS;
  const fails = (row: number): boolean | OpRejection => {
    let failed = false;
    for (const { col, c } of criteria) {
      if (--visits < 0)
        return no('range-too-large', t.info.displayName, 'the filter reads too many keys');
      const key = keyAt(cells, t, row, col, ctx);
      if (isRejection(key)) return key;
      if (key.kind === 'text' && (budget -= key.text.length) < 0)
        return no('range-too-large', t.info.displayName, 'the filter reads too much text');
      if (passes(c, key) === false) failed = true;
    }
    return failed;
  };
  const records = rowsBetween(cells, scope.top, scope.bottom);
  if (!records) return no('invalid-sheet', t.sheetName, 'the sheet index is not available');
  const blankFails = criteria.some(({ c }) => !c.blank);
  const existing: number[] = [];
  let read = 0;
  for (const record of records) {
    // `scopeOf` bounds the range of a table. A worksheet filter can name the whole grid, so its
    // stored rows count. A clear of every criterion reads no key, so it always applies.
    if (criteria.length > 0 && ++read > MAX_FILTER_RECORDS)
      return no(
        'range-too-large',
        t.info.displayName,
        `a filter reads at most ${MAX_FILTER_RECORDS} records`
      );
    if (typeof __XLSX_SHIPPING__ === 'undefined') countTableEdit('filterRows');
    if (blankFails) existing.push(record.row);
    const hidden = isHiddenRow(record.el);
    const stored = hidden && baseline?.owner(record.el) !== t.info.partName;
    if (readBoolean(attr(record.el, 'hidden')) === null)
      return no('table-unverified', t.sheetName, 'a row visibility flag does not read');
    const failed = criteria.length === 0 ? false : fails(record.row);
    if (isRejection(failed)) return failed;
    const want = failed || stored;
    if (want !== hidden) changes.set(record.row, want);
  }
  // A missing x:row is a visible blank. Each omitted row requires
  // a new CT_Row only if blanks fail. Bound that output before allocation.
  if (blankFails) {
    const missing = scope.bottom - scope.top + 1 - existing.length;
    if (missing > MAX_OUTPUT_ROWS)
      return no(
        'range-too-large',
        t.info.displayName,
        'the filter would create too many hidden rows'
      );
    let next = scope.top;
    const addGap = (until: number) => {
      while (next < until) {
        if (typeof __XLSX_SHIPPING__ === 'undefined') countTableEdit('filterOutputRows');
        changes.set(next++, true);
      }
    };
    for (const r of existing) {
      addGap(r);
      next = r + 1;
    }
    addGap(scope.bottom + 1);
  }
  return changes;
}

/** The worksheet with the row visibility of `changes`, or the part as it is. */
function withVisibility(
  part: XmlPart,
  cells: SheetIndex,
  changes: ReadonlyMap<number, boolean>,
  owner: string,
  baseline?: FilterBaseline
) {
  const sheetData = cells.sheetData;
  if (!sheetData || changes.size === 0) return part;
  const ids = new IdSource(part);
  const replaced = new Map<Element, Element | null>();
  const added: number[] = [];
  for (const [row, hide] of changes) {
    if (typeof __XLSX_SHIPPING__ === 'undefined') countTableEdit('filterRowsChanged');
    const el = cells.rows.get(row);
    if (!el) {
      if (hide) added.push(row);
      continue;
    }
    const next = withAttr(el, 'hidden', hide ? '1' : undefined);
    if (hide) baseline?.mark(next, owner);
    replaced.set(el, !hide && isBareRow(next) ? null : next);
  }
  added.sort((a, b) => a - b);
  const newRow = (row: number) => {
    const el = smlElement(ids, 'row', sheetData.kind, [
      plainAttr('r', `${row + 1}`),
      plainAttr('hidden', '1'),
    ]);
    baseline?.mark(el, owner);
    return el;
  };
  const out: Node[] = [];
  let next = 0;
  let last = 0;
  // A bare row that a show empties is dropped only when the next row states its own `@r`: a
  // row without `@r` follows the row before it.
  let pending: Element | undefined;
  for (const n of sheetData.children) {
    if (n.type !== 'element' || n.kind !== 'row') {
      out.push(n);
      continue;
    }
    const raw = attr(n, 'r');
    last = raw === undefined ? last + 1 : Number(raw);
    if (pending && raw === undefined) out.push(pending);
    pending = undefined;
    while (next < added.length && added[next]! + 1 < last) out.push(newRow(added[next++]!));
    const r = replaced.get(n);
    if (r === undefined) out.push(n);
    else if (r) out.push(r);
    else pending = withAttr(n, 'hidden', undefined);
  }
  while (next < added.length) out.push(newRow(added[next++]!));
  return withSheetData(part, { ...sheetData, children: out }, ids);
}

/**
 * The worksheet `part` after its rows and its filter flag follow `criteria`, for a filter that is
 * in the worksheet part itself (`worksheet-filter.ts`). `show` also shows the rows that the file
 * hid. `changed` says whether a row changed.
 */
export function filteredSheet(
  pkg: XlsxPackage,
  t: FilterSubject,
  scope: Scope,
  part: XmlPart,
  cells: SheetIndex,
  criteria: readonly Evaluable[],
  others: OtherFilters,
  show: boolean,
  baseline: FilterBaseline | undefined
): { readonly part: XmlPart; readonly changed: boolean } | OpRejection {
  const changes = show
    ? shownRows(cells, t, scope)
    : visibilityChanges(pkg, t, scope, cells, criteria, baseline);
  if (isRejection(changes)) return changes;
  const rows = withVisibility(part, cells, changes, t.info.partName, baseline);
  return {
    part:
      criteria.length > 0
        ? withFilterMode(rows, others, baseline)
        : withoutFilterMode(rows, others, baseline, () => onlyAutoFilters(pkg, t)),
    changed: changes.size > 0,
  };
}

/** Apply a filter op to the resolved table `t`. */
export function applyFilterOp(
  pkg: XlsxPackage,
  t: ResolvedTable,
  op: FilterOp,
  baseline: FilterBaseline | undefined
): OpResult {
  const fail = (r: OpRejection): OpResult => ({ ok: false, rejection: r });
  const name = t.info.displayName;
  const scope = scopeOf(t.info);
  if (isRejection(scope)) return fail(scope);
  const key = partKey(pkg, t);
  const tree = tableTree(pkg, key);
  if (isRejection(tree)) return fail(tree);
  const f = filterElementOf(tree);
  if (typeof f === 'string') return fail(no('table-unverified', name, f));

  let next: XmlPart | string | undefined;
  if (op.op === 'setTableFilter') {
    const column = columnOf(t, op.column);
    if (isRejection(column)) return fail(column);
    const values = valuesOf(`${name}[${column.info.name}]`, op.values, op.blank);
    if (isRejection(values)) return fail(values);
    next = withValues(tree, f, column.colId, values, op.blank === true);
  } else if (op.op !== 'reapplyTableFilter') {
    let colIds = [...f.columns.keys()];
    if (op.op === 'clearTableFilter' && op.column !== undefined) {
      const column = columnOf(t, op.column);
      if (isRejection(column)) return fail(column);
      colIds = [column.colId];
    }
    next = withoutCriteria(tree, f, colIds);
  }
  if (typeof next === 'string') return fail(no('table-unverified', name, next));
  const after = next ? filterElementOf(next) : f;
  if (typeof after === 'string') return fail(no('table-unverified', name, after));

  const part = xmlPartOf(pkg, t.sheetPart);
  const blocked = sheetBlocker(part, t);
  if (blocked) return fail(blocked);
  const locked = readBoolean(attr(child(part!.root, 'x:sheetProtection'), 'sheet'));
  if (locked === true || locked === null)
    return fail(no('locked', t.sheetName, 'a protected sheet cannot change its filters'));
  const kept = criteriaOf(after);
  const others = otherFilters(pkg, sheetTables(pkg, t.sheetPart), part!.root, t);
  const last = op.op === 'clearTableFilter' && !hasCriteria(kept);
  const shared = last ? undefined : sharedFilter(others, scope);
  if (shared) return fail(shared);
  const criteria = evaluable(t, scope, kept);
  if (isRejection(criteria)) return fail(criteria);
  const cells = sheetIndex(part!);
  const changes =
    op.op === 'showTableRows'
      ? shownRows(cells, t, scope)
      : visibilityChanges(pkg, t, scope, cells, criteria, baseline);
  if (isRejection(changes)) return fail(changes);

  const parts = new Map<string, ReturnType<typeof xmlPart>>();
  if (next) parts.set(key, xmlPart(next));
  const rows = withVisibility(part!, cells, changes, t.info.partName, baseline);
  const sheet =
    criteria.length > 0
      ? withFilterMode(rows, others, baseline)
      : withoutFilterMode(rows, others, baseline, () => onlyAutoFilters(pkg, t));
  if (sheet !== part) parts.set(t.sheetPart, xmlPart(sheet));
  return partsResult(pkg, parts, changes.size > 0);
}

/**
 * Why a resize or an append that leaves the data rows of `t` ending at `bottom` stops at the
 * filter. It stops only for a row that a filter of this store hid in the table:
 * - such a row cannot leave the table (`x:table/@ref`, 18.5.1.2), as no later clear of the table
 *   would show it;
 * - a table with such a row cannot grow past `MAX_FILTER_RECORDS`, as no clear would then apply.
 *
 * Criteria of the file alone stop nothing: a clear shows no row that was hidden at open
 * (`x:row/@hidden`, 18.3.1.73), so its rows can leave. A hidden row can also join. It gets no
 * mark, so it stays hidden, and the visibility reader gives it the reason `stored`.
 */
export function filterRowsRejection(
  pkg: XlsxPackage,
  t: ResolvedTable,
  bottom: number,
  baseline: FilterBaseline | undefined
): OpRejection | undefined {
  const { info } = t;
  if (!baseline || !info.dataRows || !info.filter?.columns.some((c) => c.criterion !== 'none'))
    return undefined;
  const [top, old] = info.dataRows;
  const shrinks = bottom < old;
  const last = top + MAX_FILTER_RECORDS - 1;
  // No filter op applies past the limit, so a table that is already past it has no mark.
  if (!shrinks && (bottom <= last || old > last)) return undefined;
  const part = xmlPartOf(pkg, t.sheetPart);
  const from = shrinks ? Math.max(top, bottom + 1) : top;
  if (!part || !hidesRows(sheetIndex(part), info.partName, [from, old], baseline)) return undefined;
  return shrinks
    ? no(
        'table-unverified',
        info.displayName,
        'the table filter hides rows that would leave the table; clear the filter first'
      )
    : no(
        'range-too-large',
        info.displayName,
        `the table filter hides rows; clear the filter before the table grows past ${MAX_FILTER_RECORDS} records`
      );
}

// ---------------------------------------------------------------- readers

/**
 * One page of a reader. `offset` starts at 0. `limit` is at most 1,000, which is also the
 * default. A larger limit is refused with `bad-value`.
 */
export interface FilterPage {
  readonly offset?: number;
  readonly limit?: number;
}

/**
 * What the distinct list reads: the column with `@id` `column` of a table of at most 100,000
 * records. A column with more than 10,000 distinct texts is refused with `range-too-large`.
 */
export interface TableFilterItemsRequest extends FilterPage {
  readonly sheet: string;
  readonly table: string;
  readonly column: number;
}

/** One distinct text of a column: the first spelling, and the records that hold it. */
export interface TableFilterItem {
  readonly text: string;
  readonly count: number;
  /** Whether the criterion of the column shows the value. Absent when it does not evaluate. */
  readonly shown?: boolean;
  /**
   * The records with the value that a filter of this column can show: the records that were not
   * hidden when the workbook opened, that have a row height other than 0, and that pass each
   * criterion of the other columns. Absent when another criterion does not evaluate.
   */
  readonly available?: number;
}

/** The distinct values of a column of a table, or of a worksheet filter. */
export interface TableFilterItems {
  /** The criterion of the column. */
  readonly criterion: 'none' | 'values' | 'unsupported';
  /** The records: the data rows of the table, or every row below the header of a worksheet filter. */
  readonly records: number;
  /** The distinct texts, without regard to case, of every page. */
  readonly total: number;
  readonly offset: number;
  /** One page of the distinct texts, in folded code-unit order. */
  readonly items: readonly TableFilterItem[];
  readonly blank: {
    readonly count: number;
    readonly shown?: boolean;
    readonly available?: number;
  };
  /** Cells with a text that is not empty. An ascending sort puts them after every number. */
  readonly text: { readonly count: number; readonly first?: string };
  /** Cells with a number, a date, a boolean or an error: a values filter cannot match them. */
  readonly other: { readonly count: number; readonly first?: string };
  /** Cells with a formula (a stale key) or a value that does not read. */
  readonly stale: { readonly count: number; readonly first?: string };
}

/** The reason of one data row that does not show. */
export type HiddenRowReason =
  /** A filter op of this store hid the row: `table` is the table with the filter. */
  | { readonly kind: 'filter'; readonly table: string }
  /**
   * The row was hidden when the workbook opened. The file does not say why, so a filter op
   * never shows it. A sort moves the row and keeps this reason.
   */
  | { readonly kind: 'stored' }
  /**
   * The row has no hidden flag, and its height is 0 (`x:row/@ht`, 18.3.1.73, or the default height
   * of the sheet). No filter op changes a height.
   */
  | { readonly kind: 'height' };

/** One data row of a table that does not show. */
export interface HiddenTableRow {
  /** The zero-based sheet row. */
  readonly row: number;
  readonly reason: HiddenRowReason;
  /** The `@id` of each table column whose criterion the row fails now. */
  readonly failing: readonly number[];
  /** The `@id` of each filtered column whose cell does not decide (a formula, a number). */
  readonly undecided: readonly number[];
}

/** The data rows of a table that do not show, with their reasons. */
export interface TableRowVisibility {
  /** Whether the table filter has a criterion. */
  readonly criteria: boolean;
  /** Whether every criterion of the table evaluates. */
  readonly evaluates: boolean;
  /** The data rows of every page. */
  readonly total: number;
  readonly offset: number;
  readonly rows: readonly HiddenTableRow[];
}

/** A reader result. */
export type FilterRead<T> =
  | { readonly ok: true; readonly value: T }
  | { readonly ok: false; readonly rejection: OpRejection };

/** A filter with its rows and its criteria, for the readers. */
export interface FilterSource {
  readonly t: FilterSubject;
  readonly scope: Scope;
  readonly cells: SheetIndex;
  readonly criteria: ReadonlyMap<number, ColumnCriterion>;
  readonly ctx: KeyContext;
}

function readTable(
  pkg: XlsxPackage,
  sheet: string,
  table: string
): (FilterSource & { readonly t: ResolvedTable }) | OpRejection {
  const t = resolveTable(pkg, sheet, table);
  if (isRejection(t)) return t;
  const scope = scopeOf(t.info);
  if (isRejection(scope)) return scope;
  const part = xmlPartOf(pkg, t.sheetPart);
  const blocked = sheetBlocker(part, t);
  if (blocked) return blocked;
  const tree = tableTree(pkg, partKey(pkg, t));
  if (isRejection(tree)) return tree;
  const f = filterElementOf(tree);
  if (typeof f === 'string') return no('table-unverified', t.info.displayName, f);
  const index = workbookIndex(pkg)!;
  return {
    t,
    scope,
    cells: sheetIndex(part!),
    criteria: criteriaOf(f),
    ctx: keyContext(pkg, index),
  };
}

export function pageOf(
  name: string,
  page: FilterPage
): { offset: number; limit: number } | OpRejection {
  const offset = page.offset ?? 0;
  const limit = page.limit ?? MAX_FILTER_PAGE;
  if (!Number.isInteger(offset) || offset < 0 || !Number.isInteger(limit) || limit < 0)
    return no('bad-value', name, 'the offset and the limit are whole numbers from 0');
  if (limit > MAX_FILTER_PAGE)
    return no('bad-value', name, `a page holds at most ${MAX_FILTER_PAGE} entries`);
  return { offset, limit };
}

/**
 * The distinct values of a column of a table, one page at a time. The read visits each existing
 * row of the data rows once, and its cell of the column. A record with no `x:row` counts as blank
 * without a visit. For `available`, it also reads the cells of the other filtered columns.
 * It refuses more than `MAX_FILTER_ITEMS` distinct texts. It never writes.
 */
function filterSummary(
  pkg: XlsxPackage,
  request: TableFilterItemsRequest,
  baseline: FilterBaseline | undefined
): FilterRead<TableFilterItems> {
  const r = readTable(pkg, request.sheet, request.table);
  if (isRejection(r)) return { ok: false, rejection: r };
  const column = columnOf(r.t, request.column);
  if (isRejection(column)) return { ok: false, rejection: column };
  return columnSummary(r, column.colId, column.info.name, baseline);
}

/**
 * The distinct values of the column at the offset `colId` of the filter `r`, named `name`, as one
 * page of all of them. A worksheet filter can name the whole grid, so its stored rows count
 * against `MAX_FILTER_RECORDS`.
 */
export function columnSummary(
  r: FilterSource,
  colId: number,
  name: string,
  baseline: FilterBaseline | undefined
): FilterRead<TableFilterItems> {
  const { t, scope, cells, ctx } = r;
  if (typeof __XLSX_SHIPPING__ === 'undefined') countTableEdit('filterSummaryBuilds');
  const c = r.criteria.get(colId) ?? { kind: 'none' as const };
  const col = scope.left + colId;
  const records = Math.max(0, scope.bottom - scope.top + 1);
  const others = evaluable(t, scope, new Map([...r.criteria].filter(([id]) => id !== colId)));
  const showable = new ShowableRecords(
    isRejection(others) ? undefined : others,
    ctx,
    t.info.partName,
    baseline,
    zeroHeights(cells.root)
  );
  const texts = new Map<string, { text: string; count: number; available: number }>();
  let valued = 0;
  let rowsRead = 0;
  let shows = 0;
  let valuedShows = 0;
  let units = MAX_FILTER_UNITS;
  const text = { count: 0, first: undefined as string | undefined };
  const other = { count: 0, first: undefined as string | undefined };
  const stale = { count: 0, first: undefined as string | undefined };
  const rows = records > 0 ? (rowsBetween(cells, scope.top, scope.bottom) ?? []) : [];
  for (const record of rows) {
    if (++rowsRead > MAX_FILTER_RECORDS)
      return {
        ok: false,
        rejection: no(
          'range-too-large',
          t.info.displayName,
          `a filter reads at most ${MAX_FILTER_RECORDS} records`
        ),
      };
    const can = +showable.shows(record);
    shows += can;
    const el = cellIn(record, col);
    if (!el) continue;
    if (typeof __XLSX_SHIPPING__ === 'undefined') countTableEdit('filterItemCells');
    const k = filterKey(el, ctx);
    const where = `${t.sheetName}!${formatCellRef({ row: record.row, col })}`;
    if (isKeyProblem(k)) {
      stale.count += 1;
      stale.first ??= where;
      valued += 1;
      valuedShows += can;
    } else if (k.kind === 'other') {
      other.count += 1;
      other.first ??= where;
      valued += 1;
      valuedShows += can;
    } else if (k.kind === 'text') {
      text.count += 1;
      text.first ??= where;
      valued += 1;
      valuedShows += can;
      if ((units -= k.text.length) < 0)
        return {
          ok: false,
          rejection: no(
            'range-too-large',
            t.info.displayName,
            'the distinct list reads too much text'
          ),
        };
      const folded = foldText(k.text);
      const item = texts.get(folded);
      if (item) {
        item.count += 1;
        item.available += can;
      } else {
        if (texts.size >= MAX_FILTER_ITEMS)
          return {
            ok: false,
            rejection: no(
              'range-too-large',
              `${t.info.displayName}[${name}]`,
              `the column holds more than ${MAX_FILTER_ITEMS} distinct values`
            ),
          };
        texts.set(folded, { text: k.text, count: 1, available: can });
      }
    }
  }
  const ordered = [...texts].sort(([a, x], [b, y]) =>
    a < b ? -1 : a > b ? 1 : x.text < y.text ? -1 : x.text > y.text ? 1 : 0
  );
  const shown = (key: FilterKey) =>
    c.kind === 'none' ? true : c.kind === 'values' ? passes(c, key) : undefined;
  const facts = (s: boolean | undefined, available: number) => ({
    ...(s === undefined ? {} : { shown: s }),
    ...(showable.known ? { available } : {}),
  });
  const items = ordered.map(([, { text, count, available }]) => ({
    text,
    count,
    ...facts(shown({ kind: 'text', text }), available),
  }));
  // A record with no `x:row` is a visible blank record.
  const blankShows = shows + (showable.missing ? records - rowsRead : 0) - valuedShows;
  return {
    ok: true,
    value: {
      criterion: c.kind,
      records,
      total: ordered.length,
      offset: 0,
      items,
      blank: {
        count: records - valued,
        ...facts(shown({ kind: 'blank' }), blankShows),
      },
      text: { count: text.count, ...(text.first ? { first: text.first } : {}) },
      other: { count: other.count, ...(other.first ? { first: other.first } : {}) },
      stale: { count: stale.count, ...(stale.first ? { first: stale.first } : {}) },
    },
  };
}

/** Keep one column and one list of the rows that do not show per store. */
export class TableFilterPages {
  #hidden = new WeakMap<
    SheetIndex,
    {
      readonly top: number;
      readonly bottom: number;
      readonly rows: readonly RowRecord[];
    }
  >();

  // The hidden flag and the height belong to the physical row (CT_Row, 18.3.1.73). Store only the
  // rows. Each page still checks current criteria and ownership. A new row index invalidates the
  // list. A row with a height of 0 does not show either (`record-height.ts`).
  hidden(cells: SheetIndex, { top, bottom }: Scope): readonly RowRecord[] {
    const last = this.#hidden.get(cells);
    if (last && last.top === top && last.bottom === bottom) return last.rows;
    const flat = zeroHeights(cells.root);
    const rows: RowRecord[] = [];
    for (const record of bottom >= top ? (rowsBetween(cells, top, bottom) ?? []) : []) {
      if (typeof __XLSX_SHIPPING__ === 'undefined') countTableEdit('visibilityRows');
      if (isHiddenRow(record.el) || flat(record.el)) rows.push(record);
    }
    this.#hidden = new WeakMap([[cells, { top, bottom, rows }]]);
    return rows;
  }

  #last?: {
    readonly pkg: WeakRef<XlsxPackage>;
    readonly key: string;
    readonly value: TableFilterItems;
  };
  read(
    pkg: XlsxPackage,
    request: TableFilterItemsRequest,
    baseline?: FilterBaseline
  ): FilterRead<TableFilterItems> {
    const { sheet, table, column } = request;
    return this.page(pkg, table, ['table', sheet, table, column], request, () =>
      filterSummary(pkg, { sheet, table, column }, baseline)
    );
  }

  /** One page of the values that `build` gives for `key`, which names one column of `pkg`. */
  page(
    pkg: XlsxPackage,
    name: string,
    names: readonly (string | number)[],
    request: FilterPage,
    build: () => FilterRead<TableFilterItems>
  ): FilterRead<TableFilterItems> {
    const page = pageOf(name, request);
    if (isRejection(page)) return { ok: false, rejection: page };
    const key = JSON.stringify(names);
    const last = this.#last;
    let summary: TableFilterItems;
    if (last && last.pkg.deref() === pkg && last.key === key) {
      if (typeof __XLSX_SHIPPING__ === 'undefined') countTableEdit('filterSummaryHits');
      summary = last.value;
    } else {
      const result = build();
      if (!result.ok) return result;
      summary = result.value;
      this.#last = { pkg: new WeakRef(pkg), key, value: summary };
    }
    const items = summary.items
      .slice(page.offset, page.offset + page.limit)
      .map((item) => ({ ...item }));
    return {
      ok: true,
      value: {
        ...summary,
        offset: page.offset,
        items,
        blank: { ...summary.blank },
        text: { ...summary.text },
        other: { ...summary.other },
        stale: { ...summary.stale },
      },
    };
  }
}

/** An uncached read for one package and page. Without a baseline a hidden row is stored. */
export function tableFilterItems(
  pkg: XlsxPackage,
  request: TableFilterItemsRequest,
  baseline?: FilterBaseline
): FilterRead<TableFilterItems> {
  return new TableFilterPages().read(pkg, request, baseline);
}

/** The columns whose criterion `record` fails now, and those whose cell does not decide. */
export function criteriaFacts(
  record: RowRecord,
  criteria: readonly Evaluable[],
  ctx: KeyContext
): { readonly failing: readonly number[]; readonly undecided: readonly number[] } {
  const failing: number[] = [];
  const undecided: number[] = [];
  for (const { col, id, c } of criteria) {
    const k = filterKey(cellIn(record, col), ctx);
    const p = isKeyProblem(k) ? undefined : passes(c, k);
    if (p === undefined) undecided.push(id);
    else if (!p) failing.push(id);
  }
  return { failing, undecided };
}

/**
 * The data rows of a table that do not show, with their reasons, one page at a time (`filter.ts`
 * header). The store supplies its own filter marks. Without those marks a hidden row is stored. A
 * row with a hidden flag has the reason of the flag, also when its height is 0.
 */
export function tableRowVisibility(
  pkg: XlsxPackage,
  request: { readonly sheet: string; readonly table: string } & FilterPage,
  baseline?: FilterBaseline,
  pages = new TableFilterPages()
): FilterRead<TableRowVisibility> {
  const r = readTable(pkg, request.sheet, request.table);
  if (isRejection(r)) return { ok: false, rejection: r };
  const { t, scope, cells, ctx } = r;
  const page = pageOf(t.info.displayName, request);
  if (isRejection(page)) return { ok: false, rejection: page };
  const own = hasCriteria(r.criteria);
  const list = evaluable(t, scope, r.criteria);
  const evaluates = !isRejection(list);

  // The tables of the sheet with criteria, for a row that another table filter hid.
  const others = sheetTables(pkg, t.sheetPart).tables.filter(
    (u) =>
      u.partName !== t.info.partName &&
      u.dataRows &&
      u.filter?.columns.some((c) => c.criterion !== 'none')
  );
  const rows: HiddenTableRow[] = [];
  const hidden = pages.hidden(cells, scope);
  for (const record of hidden.slice(page.offset, page.offset + page.limit)) {
    const row = record.row;
    const owner = baseline?.owner(record.el);
    const by =
      owner === t.info.partName && own
        ? t.info.displayName
        : owner
          ? others.find((u) => u.partName === owner)?.displayName
          : undefined;
    const reason: HiddenRowReason = !isHiddenRow(record.el)
      ? { kind: 'height' }
      : by
        ? { kind: 'filter', table: by }
        : { kind: 'stored' };
    rows.push({ row, reason, ...criteriaFacts(record, evaluates ? list : [], ctx) });
  }
  return {
    ok: true,
    value: { criteria: own, evaluates, total: hidden.length, offset: page.offset, rows },
  };
}
