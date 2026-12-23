// The filter of a worksheet (change `workbook-table-editing`, task 2.3): the ops
// `setWorksheetFilter`, `clearWorksheetFilter`, `reapplyWorksheetFilter`,
// `showWorksheetFilterRows` and `sortWorksheetFilter`, and the readers of its values and of the
// records that do not show. The ops act on the `x:autoFilter` (`CT_AutoFilter`, ECMA-376 Part 1,
// 18.3.1.2) that the worksheet has, and never add, move or remove one.
//
// The rules are those of a table filter (`filter.ts`): the criteria that evaluate, the text
// comparison, the row that stays hidden because the file hid it, and the limits. The differences:
// - The filter element and the rows are in one part. So the row edit starts from the part that the
//   filter edit made, and the transaction replaces the worksheet part once.
// - The session mark of a row that the filter hides names the worksheet part. A table filter names
//   its table part, so neither filter takes a row of the other for its own.
// - A range can name far more rows than the sheet stores, such as `A1:D1048576`. The ops visit the
//   stored rows only, and the record limit counts those. A clear that leaves no criterion reads no
//   key, so it applies above the limit too: the rows that the filter hid always show again.
//
// The defined name `_xlnm._FilterDatabase` (`CT_DefinedName`, 18.2.5) names a filter range. No op
// changes the range, so the name stays as the file holds it.
//
// The ops refuse, before any write: a worksheet with no filter, or whose filter the index records a
// problem for; a filter with an extension list; a range with no record; a protected sheet; and
// what a table filter refuses. Unless the op is a clear that leaves no criterion, they also
// refuse a table on the rows of the records, whose rows the filter would hide. A set, a reapply
// and a clear that leaves a criterion refuse a filtered column that a merged range over more than
// one record meets (`x:mergeCell`, `CT_MergeCell`, 18.3.1.54: only one record holds the value), or
// that an array or data table formula range meets (`x:f/@ref`, `CT_CellFormula`, 18.3.1.40: its
// other cells hold results with no formula of their own).
//
// A sort has the checks of a table sort (`sort.ts`), after the checks above of the filter and of a
// table on its rows. It changes the rows of the records only, never the filter element.

import { columnLetters } from '../cell-ref.ts';
import { xmlPartOf, type XlsxPackage } from '../package/package.ts';
import { attr, child } from '../package/query.ts';
import type { XmlPart } from '../package/tree.ts';
import { arrayFormulaIn, arrayFormulaWhere, arrayRangeCount } from '../store/cells.ts';
import type { OpRejection, OpResult, StructureSubject } from '../store/ops.ts';
import { sheetIndex, type SheetIndex } from '../workbook/sheet-index.ts';
import { lowerBoundInt } from '../workbook/row-trie.ts';
import { readBoolean } from '../workbook/table-definition.ts';
import { sheetTables, tableRange, type SheetTables } from '../workbook/table-index.ts';
import { sheetByName, workbookIndex, type WorkbookIndex } from '../workbook/workbook-index.ts';
import type { FilterBaseline } from './filter-baseline.ts';
import {
  criteriaOf,
  filterElementOf,
  hasCriteria,
  valuesOf,
  withValues,
  withoutCriteria,
  type FilterElement,
} from './filter-element.ts';
import {
  columnSummary,
  criteriaFacts,
  evaluable,
  filteredSheet,
  pageOf,
  type Evaluable,
  type FilterPage,
  type FilterRead,
  type Scope,
  type TableFilterItems,
  type TableFilterPages,
} from './filter.ts';
import { otherFilters, sharedFilter } from './filter-scope.ts';
import { carriers } from './formula-carriers.ts';
import { sheetListAmbiguity } from './list-children.ts';
import { isHiddenRow } from './record-height.ts';
import { unlistedTableProblem } from './resolve.ts';
import { keyContext } from './sort-keys.ts';
import { sortRecords } from './sort.ts';
import { countTableEdit } from './table-edit-work.ts';
import type { FilterSubject } from './table-op-types.ts';
import { tableListProblem } from './table-links.ts';
import { partsResult, xmlPart } from './table-package.ts';
import { rangeRef } from './table-xml.ts';
import type { WorksheetFilterOp } from './worksheet-filter-ops.ts';

declare const __XLSX_SHIPPING__: true | undefined; // `true` in the package build

const no = (
  code: OpRejection['code'],
  subject: string,
  detail: string,
  about?: StructureSubject
): OpRejection => ({ code, subject, detail, ...(about ? { about } : {}) });
const fail = (rejection: OpRejection): OpResult => ({ ok: false, rejection });
const isRejection = (r: object): r is OpRejection => 'code' in r && 'detail' in r;

/** The filter of one worksheet, with every fact that an op needs before it edits. */
interface WorksheetFilter {
  readonly subject: FilterSubject;
  readonly part: XmlPart;
  readonly tables: SheetTables;
  readonly filter: FilterElement;
  readonly scope: Scope;
}

/**
 * The problem of the table index that makes the worksheet filter uncertain. A problem with no part
 * is a problem of the worksheet filter, or of the whole table list.
 */
const filterProblem = (tables: SheetTables) =>
  tables.problems.find(
    (p) =>
      p.code === 'sheet-filter-meets-table' || (p.partName === undefined && p.relId === undefined)
  ) ?? unlistedTableProblem(tables);

/**
 * Whether the table index shows no reason against an op on the worksheet filter. It reads the
 * index only, for a control that must know it often. `worksheetRowVisibility` and each op also
 * check the filter element, the sheet list and the rows.
 */
export const worksheetFilterListed = (tables: SheetTables): boolean => {
  const { filter } = tables;
  return (
    filter?.range !== undefined &&
    filter.range[2] > filter.range[0] &&
    !filter.extensions &&
    !filterProblem(tables)
  );
};

/** The filter of the worksheet `part`, or why an op cannot use it. */
function filterOf(
  pkg: XlsxPackage,
  part: XmlPart,
  sheetName: string
): WorksheetFilter | OpRejection {
  const tables = sheetTables(pkg, part.partName);
  const info = tables.filter;
  const about = { kind: 'filter', name: sheetName } as const;
  if (!info)
    return no('table-unknown', sheetName, 'the worksheet has no filter (autoFilter)', about);
  const problem = filterProblem(tables);
  if (problem || !info.range)
    return no(
      'table-unverified',
      sheetName,
      `the worksheet filter cannot be verified: ${problem?.code ?? 'bad-filter-ref'}`,
      about
    );
  const ref = rangeRef(info.range);
  const name = `${sheetName}!${ref}`;
  const here = { ...about, range: ref };
  if (info.extensions)
    return no('table-unverified', name, 'the worksheet filter has an extension list', here);
  const [header, left, bottom, right] = info.range;
  if (bottom <= header)
    return no('table-unverified', name, 'the filter range has a header row and no records', here);
  const filter = filterElementOf(part, 'worksheet');
  if (typeof filter === 'string') return no('table-unverified', name, filter, here);
  return {
    // The mark of a hidden row names the part that holds the filter.
    subject: { sheetName, sheetPart: part.partName, info: columnsOf(name, part, filter, left) },
    part,
    tables,
    filter,
    scope: { top: header + 1, bottom, left, right },
  };
}

/** The columns that have a filter column, by `@colId`, each named by its letters. */
function columnsOf(
  displayName: string,
  part: XmlPart,
  filter: FilterElement,
  left: number
): FilterSubject['info'] {
  const columns: Record<number, { readonly name: string; readonly id: number }> =
    Object.create(null);
  for (const colId of filter.columns.keys())
    columns[colId] = { name: columnLetters(left + colId + 1), id: colId };
  return { displayName, partName: part.partName, columns };
}

/** Why `colId` is not a column of the filter range. */
function columnRejection(w: WorksheetFilter, colId: unknown): OpRejection | undefined {
  const name = w.subject.info.displayName;
  if (!Number.isInteger(colId))
    return no('bad-value', name, '`colId` is the zero-based position of a column in the range');
  const width = w.scope.right - w.scope.left + 1;
  return (colId as number) < 0 || (colId as number) >= width
    ? no('table-unknown', `${name}[#${String(colId)}]`, 'the filter range has no such column')
    : undefined;
}

/** Sort the records of the filter. */
function sorted(
  pkg: XlsxPackage,
  w: WorksheetFilter,
  op: Extract<WorksheetFilterOp, { op: 'sortWorksheetFilter' }>
): OpResult {
  const beside = tableOnRows(w);
  if (beside) return fail(beside);
  const { top, bottom, left, right } = w.scope;
  const { displayName, partName } = w.subject.info;
  const filter = w.tables.filter;
  return sortRecords(
    pkg,
    {
      sheetName: w.subject.sheetName,
      sheetPart: partName,
      info: {
        displayName,
        partName,
        range: [top - 1, left, bottom, right],
        dataRows: [top, bottom],
        columns: [],
        ...(filter ? { filter } : {}),
      },
    },
    op.keys,
    op.caseSensitive,
    op.confirm === 'move-hidden-rows'
  );
}

/** The worksheet with the criteria that `op` asks for, or undefined when they stay the same. */
function withCriteria(
  w: WorksheetFilter,
  op: Exclude<WorksheetFilterOp, { op: 'sortWorksheetFilter' }>
): XmlPart | OpRejection | undefined {
  const { filter, part, scope } = w;
  const name = w.subject.info.displayName;
  let next: XmlPart | string | undefined;
  if (op.op === 'setWorksheetFilter') {
    const column = columnRejection(w, op.colId);
    if (column) return column;
    const label = `${name}[${columnLetters(scope.left + op.colId + 1)}]`;
    const values = valuesOf(label, op.values, op.blank);
    if (!Array.isArray(values)) return values;
    next = withValues(part, filter, op.colId, values, op.blank === true);
  } else if (op.op !== 'reapplyWorksheetFilter') {
    let colIds = [...filter.columns.keys()];
    if (op.op === 'clearWorksheetFilter' && op.colId !== undefined) {
      const column = columnRejection(w, op.colId);
      if (column) return column;
      colIds = [op.colId];
    }
    next = withoutCriteria(part, filter, colIds);
  }
  return typeof next === 'string' ? no('table-unverified', name, next) : next;
}

/** Why a table of the sheet is on the rows of the records: the filter would hide its rows. */
function tableOnRows(w: WorksheetFilter): OpRejection | undefined {
  const { top, bottom } = w.scope;
  const table = w.tables.tables.find((t) => t.range[0] <= bottom && t.range[2] >= top);
  return (
    table &&
    no(
      'table-overlap',
      w.subject.info.displayName,
      `the table ${table.displayName} is on the rows of the worksheet filter`,
      { kind: 'table', name: table.displayName }
    )
  );
}

/**
 * The array or data table range (`x:f/@ref`, `CT_CellFormula`, 18.3.1.40) on the records that a
 * refusal names: the first range of the first filter column that has one, in the order of
 * `criteria`. `cols` holds the columns of `criteria`, sorted. The ranges are read in at most two
 * passes, whatever the number of filter columns.
 */
function arrayOnColumns(
  part: XmlPart,
  { top, bottom }: Scope,
  criteria: readonly Evaluable[],
  cols: Int32Array
): string | undefined {
  const first = criteria[0]!.col;
  // How many ranges start (+) and end (-) at each place in `cols`.
  const edges = new Int32Array(cols.length + 1);
  const found = arrayFormulaWhere(part, ([r0, c0, r1, c1]) => {
    if (top > r1 || bottom < r0) return false;
    if (c0 <= first && c1 >= first) return true;
    const from = lowerBoundInt(cols, c0);
    const to = lowerBoundInt(cols, c1 + 1);
    if (from < to) {
      edges[from]! += 1;
      edges[to]! -= 1;
    }
    return false;
  });
  if (found !== undefined) return found;
  const held = new Set<number>();
  let open = 0;
  cols.forEach((col, i) => {
    open += edges[i]!;
    if (open > 0) held.add(col);
  });
  const next = criteria.find(({ col }) => held.has(col));
  return next && arrayFormulaIn(part, top, next.col, bottom, next.col);
}

/**
 * Why the cells of a filtered column are not one own value for each record. A file can hold many
 * filter columns and many ranges, so each range finds its columns by a binary search.
 *
 * @internal Exported for the work tests. Not on any entry.
 */
export function keyRangeRejection(
  part: XmlPart,
  { subject, scope }: Pick<WorksheetFilter, 'subject' | 'scope'>,
  criteria: readonly Evaluable[]
): OpRejection | undefined {
  if (criteria.length === 0) return undefined;
  const { sheetName } = subject;
  const { top, bottom } = scope;
  const cols = Int32Array.from(criteria, ({ col }) => col).sort();
  const merges = carriers(
    part.root,
    (e) => e.local === 'mergeCell',
    undefined,
    (e) => e.local === 'sheetData'
  );
  for (const { el } of merges) {
    const ref = attr(el, 'ref');
    const box = tableRange(ref);
    if (
      box &&
      (box[0] === box[2] ||
        box[0] > bottom ||
        box[2] < top ||
        // No filter column is at or after the left of the range and at or before its right.
        !(cols[lowerBoundInt(cols, box[1])]! <= box[3]))
    )
      continue;
    const name = `${sheetName}!${ref ?? '?'}`;
    return no('table-overlap', name, 'a merged range joins cells of a filtered column', {
      kind: 'merged-range',
      name,
    });
  }
  if (arrayRangeCount(part).unreadable > 0)
    return no('table-overlap', sheetName, 'an array or data table formula range does not read');
  const array = arrayOnColumns(part, scope, criteria, cols);
  return array === undefined
    ? undefined
    : no(
        'table-overlap',
        `${sheetName}!${array}`,
        'a filtered column holds results of an array or data table formula'
      );
}

/**
 * Apply one op of the worksheet filter. `baseline` gives the visibility marks of this session.
 * Without these marks every hidden row counts as hidden at open.
 */
export function applyWorksheetFilterOp(
  pkg: XlsxPackage,
  op: WorksheetFilterOp,
  baseline?: FilterBaseline
): OpResult {
  const r = applyOne(pkg, op, baseline);
  if (typeof __XLSX_SHIPPING__ === 'undefined') countTableEdit(r.ok ? 'appliedOps' : 'refusedOps');
  return r;
}

/** The worksheet `name` with its cell index, or why its rows and tables are not certain. */
function worksheetOf(
  pkg: XlsxPackage,
  name: unknown
):
  | {
      readonly name: string;
      readonly index: WorkbookIndex;
      readonly part: XmlPart;
      readonly cells: SheetIndex;
    }
  | OpRejection {
  if (typeof name !== 'string')
    return no('bad-value', String(name), 'the worksheet is named by a text');
  const index = workbookIndex(pkg);
  const book = xmlPartOf(pkg, index?.mainPart);
  const list = book && sheetListAmbiguity(book.root);
  if (list) return no('table-unverified', name, list);
  const entry = index ? sheetByName(index, name) : undefined;
  const part = entry?.kind === 'worksheet' ? xmlPartOf(pkg, entry.partName) : undefined;
  if (!index || !entry || !part || part.root.kind !== 'worksheet')
    return no('unknown-sheet', name, `no worksheet is named ${JSON.stringify(name)}`);
  // The checks of a table op on its worksheet (`apply.ts`, `listBlocker`): a table that the list
  // omits can be on the rows, and an index problem hides the place of a row or a cell.
  const tables = tableListProblem(pkg, part);
  if (tables) return no('table-unverified', entry.name, tables);
  const cells = sheetIndex(part);
  const problem = cells.problems[0];
  if (problem) return no('invalid-sheet', entry.name, `${problem.code} at ${problem.at ?? '?'}`);
  return { name: entry.name, index, part, cells };
}

/** One record of a worksheet filter that does not show. */
export interface HiddenWorksheetRow {
  /** The zero-based sheet row. */
  readonly row: number;
  /**
   * `filter`: the filter hid the row in this session, and it has a criterion. `stored`: the row
   * was hidden when the workbook opened, and the file does not say why. `height`: the row has no
   * hidden flag, and its height is 0 (`x:row/@ht`, 18.3.1.73, or the default height of the sheet).
   * No filter op changes a height.
   */
  readonly reason: 'filter' | 'stored' | 'height';
  /** The `colId` of each column whose criterion the row fails now. */
  readonly failing: readonly number[];
  /** The `colId` of each filtered column whose cell does not decide (a formula, a number). */
  readonly undecided: readonly number[];
}

/** The filter of a worksheet and the records that do not show, for the text that a user reads. */
export interface WorksheetRowVisibility {
  /** `x:autoFilter/@ref` (`CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2), with its header row. */
  readonly range: string;
  /** Every record of the range, also one with no stored row. */
  readonly records: number;
  /** Whether the filter has a criterion. `sortWorksheetFilter` then refuses. */
  readonly criteria: boolean;
  /** Whether every criterion evaluates. */
  readonly evaluates: boolean;
  /** Whether the filter holds an `x:sortState` (18.3.1.92). `sortWorksheetFilter` then refuses. */
  readonly sortState: boolean;
  /** The records of every page. */
  readonly total: number;
  readonly offset: number;
  /** One page of the records that do not show, in sheet order. */
  readonly rows: readonly HiddenWorksheetRow[];
}

/** Read the records of the filter of a worksheet that do not show. It never writes. */
export function worksheetRowVisibility(
  pkg: XlsxPackage,
  request: { readonly sheet: string } & FilterPage,
  baseline: FilterBaseline | undefined,
  pages: TableFilterPages
): FilterRead<WorksheetRowVisibility> {
  const sheet = worksheetOf(pkg, request.sheet);
  if (isRejection(sheet)) return { ok: false, rejection: sheet };
  const w = filterOf(pkg, sheet.part, sheet.name);
  if (isRejection(w)) return { ok: false, rejection: w };
  const { displayName, partName } = w.subject.info;
  const page = pageOf(displayName, request);
  if (isRejection(page)) return { ok: false, rejection: page };
  const { top, bottom, left, right } = w.scope;
  const kept = criteriaOf(w.filter);
  const criteria = hasCriteria(kept);
  const list = evaluable(w.subject, w.scope, kept);
  const evaluates = !isRejection(list);
  const ctx = keyContext(pkg, sheet.index);
  const hidden = pages.hidden(sheet.cells, w.scope);
  return {
    ok: true,
    value: {
      range: rangeRef([top - 1, left, bottom, right]),
      records: bottom - top + 1,
      criteria,
      evaluates,
      sortState: w.tables.filter?.sort !== undefined,
      total: hidden.length,
      offset: page.offset,
      rows: hidden.slice(page.offset, page.offset + page.limit).map((record) => ({
        row: record.row,
        reason: !isHiddenRow(record.el)
          ? 'height'
          : criteria && baseline?.owner(record.el) === partName
            ? 'filter'
            : 'stored',
        ...criteriaFacts(record, evaluates ? list : [], ctx),
      })),
    },
  };
}

/**
 * What the distinct list of a worksheet filter reads: the column `colId`, which counts from 0 at
 * the left of the filter range (`x:filterColumn/@colId`, 18.3.2.7). A range with more than 100,000
 * stored rows, or a column with more than 10,000 distinct texts, is refused with `range-too-large`.
 */
export interface WorksheetFilterItemsRequest extends FilterPage {
  readonly sheet: string;
  readonly colId: number;
}

/** Read the distinct values of one column of a worksheet filter, one page at a time. */
export function worksheetFilterItems(
  pkg: XlsxPackage,
  request: WorksheetFilterItemsRequest,
  baseline: FilterBaseline | undefined,
  pages: TableFilterPages
): FilterRead<TableFilterItems> {
  const { sheet: name, colId } = request;
  return pages.page(pkg, String(name), ['worksheet', name, colId], request, () => {
    const sheet = worksheetOf(pkg, name);
    if (isRejection(sheet)) return { ok: false, rejection: sheet };
    const w = filterOf(pkg, sheet.part, sheet.name);
    if (isRejection(w)) return { ok: false, rejection: w };
    const column = columnRejection(w, colId);
    if (column) return { ok: false, rejection: column };
    return columnSummary(
      {
        t: w.subject,
        scope: w.scope,
        cells: sheet.cells,
        criteria: criteriaOf(w.filter),
        ctx: keyContext(pkg, sheet.index),
      },
      colId,
      columnLetters(w.scope.left + colId + 1),
      baseline
    );
  });
}

function applyOne(
  pkg: XlsxPackage,
  op: WorksheetFilterOp,
  baseline: FilterBaseline | undefined
): OpResult {
  const sheet = worksheetOf(pkg, op.sheet);
  if (isRejection(sheet)) return fail(sheet);
  const { part } = sheet;
  // No permission of `x:sheetProtection` (`CT_SheetProtection`, 18.3.1.85) allows a filter edit.
  const locked = readBoolean(attr(child(part.root, 'x:sheetProtection'), 'sheet'));
  if (locked === true || locked === null)
    return fail(no('locked', sheet.name, 'a protected sheet cannot change its filters'));
  const w = filterOf(pkg, part, sheet.name);
  if (isRejection(w)) return fail(w);
  if (op.op === 'sortWorksheetFilter') return sorted(pkg, w, op);
  const name = w.subject.info.displayName;
  if (op.op === 'showWorksheetFilterRows' && op.confirm !== 'show-hidden-rows')
    return fail(
      no(
        'table-destructive',
        name,
        'the file does not say why the rows are hidden; the op needs `confirm: "show-hidden-rows"`'
      )
    );

  const edited = withCriteria(w, op);
  if (edited && isRejection(edited)) return fail(edited);
  // Each later step reads the part that the step before it made, in the one worksheet part.
  const base = edited ?? part;
  const after = filterElementOf(base, 'worksheet');
  if (typeof after === 'string') return fail(no('table-unverified', name, after));
  const kept = criteriaOf(after);
  const subject: FilterSubject = {
    ...w.subject,
    info: columnsOf(name, part, after, w.scope.left),
  };
  const others = otherFilters(pkg, w.tables, part.root, subject);
  if (op.op !== 'clearWorksheetFilter' || hasCriteria(kept)) {
    const shared = tableOnRows(w) ?? sharedFilter(others, w.scope);
    if (shared) return fail(shared);
  }
  const criteria = evaluable(subject, w.scope, kept);
  if (isRejection(criteria)) return fail(criteria);
  const keys = keyRangeRejection(part, w, criteria);
  if (keys) return fail(keys);
  const show = op.op === 'showWorksheetFilterRows';
  const cells = sheetIndex(base);
  const next = filteredSheet(pkg, subject, w.scope, base, cells, criteria, others, show, baseline);
  if (isRejection(next)) return fail(next);
  return partsResult(
    pkg,
    new Map(next.part === part ? [] : [[part.partName, xmlPart(next.part)]]),
    next.changed
  );
}
