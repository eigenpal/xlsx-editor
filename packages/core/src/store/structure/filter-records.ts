// The filter of the edited worksheet under a row insert or delete (design D4, "Sheet filter").
//
// `x:worksheet/x:autoFilter` (`CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2) names the filtered range
// in `@ref` (`ST_Ref`, 18.18.62). Its first row is the header, and each later row is a record. A
// row edit moves `@ref` by the position rules of `axis.ts`, as it moves the defined name
// `_xlnm._FilterDatabase` (18.2.5) of the same range. `x:filterColumn/@colId` (`CT_FilterColumn`,
// 18.3.2.7) counts columns, so a row edit does not change it. A column edit would, so the filter
// still refuses each column edit.
//
// - A filter that the store cannot read whole refuses each structural edit of its sheet: two
//   filters, an unreadable `@ref` or `@colId`, a sort state (`CT_SortState`, 18.3.1.92), an
//   extension list, or content in another namespace. Each can hold a range that does not move.
// - A row edit outside the filtered range, or an insert at its header row, is a plain move. A row
//   below the last record stays outside the range too, so an insert there is refused when a total
//   or a balance lower on the sheet would leave it out (`record-watch.ts`), or when only a part of
//   a repeated balance would take it (`record-ends.ts`).
// - A row edit inside the range changes one record. It keeps the header and at least one record,
//   and it never deletes a record that the grid does not show: `x:row/@hidden` (`CT_Row`,
//   18.3.1.73) does not say whether the filter or the user hid the row.
// - The filter does not run again, so each row keeps its `@hidden` flag, and a new row has none.
// - A formula or a defined name that would lose the deleted record, or leave out the new one,
//   refuses the edit (`references.ts`, `record-watch.ts`). So does a range that would lose the amounts
//   of other records, because the deleted record holds their total (`record-lost.ts`). These checks also read the columns with
//   data that touch the filter, because a list can have an amount beside its filter (`listScope`).
//   They read the cells of any other column whose formula takes an amount of its own record too,
//   such as a net amount with an empty column before it (`record-cells.ts`).
// - A new record takes the cell formats (`x:c/@s`, `CT_Cell`, 18.3.1.4) of a neighbor record in the
//   columns of the filter, and no value or formula. The neighbor is the record above. The first
//   record has the header above it, so an insert there reads the record below.
//
// The standard gives no rule for a row edit of a filtered range. These are project decisions.
//
// Each check reads the filter element, one row, and the merged ranges that exist. Nothing loops
// over the rows or columns that `@ref` names.

import type { Element, XmlPart } from '../package/tree.ts';
import { NS } from '../package/namespaces.ts';
import { attr, child, children, elements, intAttr } from '../package/query.ts';
import { columnFormatAt, formatIndex } from '../workbook/inherited-format.ts';
import {
  cellKey,
  rowRecordOf,
  sheetIndex,
  type CellEntry,
  type SheetIndex,
} from '../workbook/sheet-index.ts';
import { readBoolean, readFilter } from '../workbook/table-definition.ts';
import type { TableProblemCode, TableRange } from '../workbook/table-types.ts';
import { formatCellRef } from '../cell-ref.ts';
import { mergedBoxesMeeting } from '../store/merge-cells.ts';
import { readSheetProtection } from '../store/sheet-protection.ts';
import { IdSource, plainAttr, smlElement } from '../store/tree-edit.ts';
import type { OpRejection } from '../store/ops.ts';
import { pushedOut, type AxisEdit } from './axis.ts';
import type { ListScope, RecordScope } from './record-cells.ts';
import { blocked, boxRef, gridFull } from './sheet-cells.ts';

/** Why a row edit of the records of a worksheet filter, or an insert below them, is refused. */
export type FilterRejectionCode =
  /** A delete of the header row of the filter. */
  | 'filter-header'
  /** A delete that would leave the filter with no record. */
  | 'filter-last-record'
  /** A delete of a record in a hidden row. */
  | 'filter-hidden-record'
  /** An insert or a delete of more than one row inside the filtered range. */
  | 'filter-row-count'
  /** An insert or a delete of a record on a protected sheet that allows other row edits. */
  | 'filter-protected'
  /** An insert: a range starts directly below the new record, so it would leave it out. */
  | 'filter-range-start'
  /** An insert: a range ends directly above the new record, so it would leave it out. */
  | 'filter-range-end'
  /** An insert: a formula reads single records next to the new one, so it would skip it. */
  | 'filter-record-chain'
  /**
   * A delete: a formula or a defined name has a reference that names only the record, or a range
   * that takes the total of other records from it. `causeCell` then names the cell of that total.
   */
  | 'filter-record-used';

/** What a row edit does to one record of the filter. */
export interface RecordEdit {
  readonly scope: RecordScope;
  /** The records with the columns of the list, for the checks of formulas and defined names. */
  readonly list: ListScope;
  /** Set for an insert below the last record. The filter does not take that row. */
  readonly outside?: boolean;
  /** The 0-based row whose cell formats a new record takes. Absent for a delete. */
  readonly template?: number;
  /** For a delete: the index of the edited sheet, before the edit. */
  readonly index?: SheetIndex;
  /** For a delete: the cells of the record. */
  readonly deleted?: readonly CellEntry[];
  /** For a delete: the cells of the rows above and below the record. */
  readonly beside?: readonly (readonly CellEntry[])[];
}

/** The label of a filter in a refusal, as `blockers.ts` labels a worksheet element. */
const label = (part: XmlPart) => `x:autoFilter (${part.partName})`;

/** The range of each filter element, or why the store cannot move it. */
const reads = new WeakMap<Element, TableRange | string>();

/** Whether every element below `el` is a plain element of the filter, with no extension list. */
function plainContent(el: Element): boolean {
  const queue = elements(el);
  for (const next of queue) {
    if (next.ns !== NS.x || next.local === 'extLst') return false;
    for (const inner of next.children) if (inner.type === 'element') queue.push(inner);
  }
  return true;
}

function readRange(el: Element): TableRange | string {
  const known = reads.get(el);
  if (known !== undefined) return known;
  const problems = new Set<TableProblemCode>();
  const filter = readFilter(el, { kind: 'sheet' }, problems);
  const own = elements(el).every((c) => c.local === 'filterColumn');
  const refOnly = el.attrs.every((a) => a.ns !== '' || a.local === 'ref');
  const read =
    !filter.range || problems.size > 0
      ? 'the editor cannot read its range or its columns'
      : filter.sort
        ? 'it holds a sort range, and the editor does not move it'
        : !own || !refOnly || !plainContent(el)
          ? 'it holds content that can refer to cells, and the editor does not move it'
          : filter.range;
  reads.set(el, read);
  return read;
}

/** The range of the sheet filter, undefined with no filter, or why the store cannot move it. */
function filterRange(root: Element): TableRange | string | undefined {
  const filters = children(root, 'x:autoFilter');
  if (filters.length === 0) return undefined;
  return filters.length > 1 ? 'the sheet has more than one filter' : readRange(filters[0]!);
}

/** The range of the sheet filter, or undefined with no filter that the store can move. */
export function sheetFilterRange(part: XmlPart): TableRange | undefined {
  const range = filterRange(part.root);
  return typeof range === 'string' ? undefined : range;
}

const filterBlocked = (part: XmlPart, name: string, why: string): OpRejection =>
  blocked(label(part), why, { kind: 'filter', name });

/** Why the filter of the edited sheet refuses each structural edit, or undefined. */
export function filterBlocker(part: XmlPart, name: string): OpRejection | undefined {
  const range = filterRange(part.root);
  return typeof range === 'string' ? filterBlocked(part, name, range) : undefined;
}

/** Why the filter of the edited sheet refuses each insert and delete of columns, or undefined. */
export function filterColumnBlocker(part: XmlPart, name: string): OpRejection | undefined {
  return child(part.root, 'x:autoFilter')
    ? filterBlocked(
        part,
        name,
        'it counts the columns of its range, and the editor does not change them'
      )
    : undefined;
}

/** Whether a row record takes no space in the grid, or its flag cannot be read. */
function hiddenRow(row: Element | undefined): boolean {
  if (!row) return false;
  const height = attr(row, 'ht');
  return (
    (readBoolean(attr(row, 'hidden')) ?? attr(row, 'hidden') !== undefined) ||
    (height !== undefined && Number(height) < 1)
  );
}

/** Whether the sheet hides each row that has no record of its own (`CT_SheetFormatPr`, 18.3.1.81). */
function hidesDefaultRows(root: Element): boolean {
  const format = child(root, 'x:sheetFormatPr');
  const height = attr(format, 'defaultRowHeight');
  return (
    readBoolean(attr(format, 'zeroHeight')) === true ||
    (readBoolean(attr(format, 'customHeight')) === true && Number(height) < 1)
  );
}

/** Whether a cell holds a value or a formula. */
const hasData = (el: Element) => el.children.some((n) => n.type === 'element');

/**
 * The filter columns, and each column with a value or a formula in the records that touches them,
 * up to the first column with none, with the rows with data next to the row `at`, and the number of
 * records with data. The reads are the cells that exist.
 */
function listScope(index: SheetIndex, scope: RecordScope, at: number): ListScope {
  const filled = new Set<number>();
  for (const { row, col, el } of index.cells.values()) {
    if (row < scope.top || row > scope.bottom || (col >= scope.left && col <= scope.right))
      continue;
    if (!filled.has(col) && hasData(el)) filled.add(col);
  }
  let { left, right } = scope;
  while (filled.has(left - 1)) left -= 1;
  while (filled.has(right + 1)) right += 1;
  let before: number | undefined;
  let after: number | undefined;
  let second: number | undefined;
  const data = new Map<number, { above?: number; below?: number }>();
  const records = new Set<number>();
  for (const { row, col, el } of index.cells.values()) {
    if (row < scope.top || row > scope.bottom || !hasData(el)) continue;
    let edge = data.get(col);
    if (!edge) data.set(col, (edge = {}));
    if (row < at) edge.above = Math.max(edge.above ?? row, row);
    else edge.below = Math.min(edge.below ?? row, row);
    if (col < left || col > right) continue;
    records.add(row);
    if (row < at) before = Math.max(before ?? row, row);
    else if (after === undefined || row < after) [after, second] = [row, after];
    else if (row > after) second = Math.min(second ?? row, row);
  }
  const edges = new Map([...data].filter(([col]) => col >= left && col <= right));
  const holdsData = (row: number, col: number) => {
    const cell = index.cells.get(cellKey(row, col));
    return cell !== undefined && hasData(cell.el);
  };
  const near = { before, after, second, edges, data, records: records.size, filled: holdsData };
  return { ...scope, left, right, filterLeft: scope.left, filterRight: scope.right, ...near };
}

/**
 * What the row edit `edit` does to a record of the sheet filter: the record edit, undefined for a
 * plain move, or the refusal. `part` is the edited sheet before the edit, and `filterBlocker`
 * passed it.
 */
export function filterRecordEdit(
  part: XmlPart,
  name: string,
  edit: AxisEdit
): RecordEdit | OpRejection | undefined {
  const range = filterRange(part.root);
  if (range === undefined || edit.axis !== 'rows') return undefined;
  if (typeof range === 'string') return filterBlocked(part, name, range);
  const [header, left, last, right] = range;
  const ref = `${name}!${boxRef({ r0: header, c0: left, r1: last, c1: right })}`;
  const { at, count, kind } = edit;
  const end = at + count - 1;
  if (pushedOut(edit, last)) return gridFull(ref, { kind: 'filter', name });
  const outside = kind === 'insert' && at > last && last > header;
  if (kind === 'insert' ? at <= header || at > last : end < header || at > last)
    if (!outside) return undefined;
  const index = sheetIndex(part);
  const scope: RecordScope = { left, right, top: header + 1, bottom: last };
  if (outside) return { scope, list: listScope(index, scope, at), outside };

  const refuse = (code: FilterRejectionCode, detail: string): OpRejection => ({
    code,
    subject: ref,
    detail: `${ref}: ${detail}`,
  });
  if (kind === 'delete') {
    if (at <= header) return refuse('filter-header', 'the edit deletes the header row');
    if (at === header + 1 && end >= last)
      return refuse('filter-last-record', 'the edit leaves no record');
  }
  if (count !== 1) return refuse('filter-row-count', `the edit names ${count} rows`);
  // A sheet that is protected keeps its records, also when it allows the plain row edit: a new
  // record would take the lock state of its neighbor.
  if (readSheetProtection(part.root)) return refuse('filter-protected', 'the sheet is protected');
  if (hidesDefaultRows(part.root))
    return filterBlocked(part, name, 'the sheet hides the rows that have no height of their own');
  const record = kind === 'delete' ? rowRecordOf(index, at) : undefined;
  if (hiddenRow(record?.el)) return refuse('filter-hidden-record', `row ${at + 1} is hidden`);
  // A merged range that joins this record to another row holds one value for both.
  for (const [top, c0, bottom, c1] of mergedBoxesMeeting(part.root, [at, left, at, right]))
    if (kind === 'insert' ? top < at : top < bottom) {
      const merged = `${name}!${boxRef({ r0: top, c0, r1: bottom, c1 })}`;
      return blocked(merged, 'the edit changes a merged range that joins two records', {
        kind: 'merged-range',
        name: merged,
      });
    }
  const first = at === header + 1;
  const list = listScope(index, scope, at);
  if (kind === 'delete') {
    const beside = [at - 1, at + 1].map((row) => rowRecordOf(index, row)?.byCol ?? []);
    return { scope, list, index, deleted: record?.byCol ?? [], beside };
  }
  return { scope, list, template: first ? at : at - 1 };
}

/**
 * The moved worksheet part `part` with the row of the new record at the 0-based row `at`. Its
 * cells take the formats of the cells that row `template` of `source`, the part before the edit,
 * holds in the filter columns. A cell whose format the column gives already is not written.
 */
export function withNewRecord(
  part: XmlPart,
  source: XmlPart,
  at: number,
  { scope, template }: RecordEdit
): XmlPart {
  const record = template === undefined ? undefined : rowRecordOf(sheetIndex(source), template);
  const formats: (readonly [number, number])[] = [];
  for (const { col, el } of record?.byCol ?? []) {
    if (col < scope.left || col > scope.right) continue;
    const format = formatIndex(attr(el, 's')) ?? 0;
    if (format !== (columnFormatAt(source.root, col) ?? 0)) formats.push([col, format]);
  }
  const data = part.root.children.findIndex((n) => n.type === 'element' && n.kind === 'sheetData');
  const sheetData = part.root.children[data];
  if (formats.length === 0 || sheetData?.type !== 'element') return part;
  const ids = new IdSource(part);
  const cells = formats.map(([col, format]) =>
    smlElement(ids, 'c', 'row', [
      plainAttr('r', formatCellRef({ row: at, col })),
      plainAttr('s', String(format)),
    ])
  );
  const row = smlElement(ids, 'row', 'sheetData', [plainAttr('r', String(at + 1))], cells);
  const rows = [...sheetData.children];
  const after = rows.findIndex((n) => n.type === 'element' && (intAttr(n, 'r') ?? 0) > at + 1);
  rows.splice(after < 0 ? rows.length : after, 0, row);
  const next = part.root.children.slice();
  next[data] = { ...sheetData, children: rows };
  return { partName: part.partName, root: { ...part.root, children: next }, nextId: ids.next };
}
