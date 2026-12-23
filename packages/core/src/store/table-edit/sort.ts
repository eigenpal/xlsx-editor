// `sortTable` (change `workbook-table-editing`, task 2.2): put the records of a table in the
// order of up to 64 keys, or refuse before any cell changes. `sortWorksheetFilter` does the same
// for the range of the filter that a worksheet has (`worksheet-filter.ts`).
//
// A record is one row of the data rows of the table (`x:table/@ref`, `@headerRowCount` and
// `@totalsRowCount`, `CT_Table`, ECMA-376 Part 1, 18.5.1.2). The header and totals rows stay in
// place. The sort moves each whole `x:row` (`CT_Row`, 18.3.1.73) of the records with its
// settings (height, style, `@hidden`) and its cells (`x:c`, 18.3.1.4) with their values, styles
// and formulas, so a record keeps its data, its format and its visibility. A record without an
// `x:row` is an empty record. The sort writes `@r` of each moved row and cell, and the
// references of a moved formula to its own row (`sort-references.ts`).
//
// The order (`sort-keys.ts`) is stable and frozen: every key cell is read once before any
// record moves, the records are ordered by the keys in turn, and records that all keys leave
// equal keep their order. The sort is saved as the sort state of the table (`sort-state.ts`,
// `x:sortState`, 18.3.1.92), in the same transaction. An order that moves nothing writes only a
// sort state that changed, and a sort state that the table holds already changes nothing.
//
// The sort refuses, before any write, what it cannot prove (`sort-checks.ts`, `sort-scan.ts`):
// keys that are not one to 64 distinct columns of the table; more than `MAX_SORT_RECORDS`
// records; a filter of the table with criteria (`x:filterColumn`, 18.3.2.7), which task 2.3
// owns; a sort state of the table that holds content that a new one would drop; a sort state of
// the sheet that meets the records, which would no longer describe the order; a key cell with
// a formula (a stale key) or a value that does not read; a formula of a record that would name another cell after the move, a
// shared formula, and a formula in Markup Compatibility content; and every refusal of the
// checks. Each move goes through `WorkbookDocumentStore.transact` as one part change with its
// inverse, so undo, redo, save and reopen give the same rows.
//
// The records of a worksheet filter are the rows below the first row of its range (`x:autoFilter`,
// `CT_AutoFilter`, 18.3.1.2). Every check is the one of a table, with four differences:
// - The filter that owns the records is exempt from the check of the other filters and sort states
//   of the sheet. No other filter is, also not one with the same range.
// - The sort writes no `x:sortState`, which `CT_AutoFilter` does not require. A filter that holds
//   one is refused, because it would describe an order that the records no longer have.
// - A hidden record moves only after a confirmation (`moveHidden`). A table has a notice for its
//   hidden records, so `sortTable` keeps its rule: it moves them without a question.
// - No table owns the records, so a structured reference to the current row is never their own.

import { columnLetters, formatCellRef } from '../cell-ref.ts';
import {
  equivalentPartName,
  xmlPartOf,
  type PackagePart,
  type XlsxPackage,
} from '../package/package.ts';
import { attr, child, textOf } from '../package/query.ts';
import type { Element, Node, XmlPart } from '../package/tree.ts';
import { widenDimension } from '../store/dimension.ts';
import type { OpRejection, OpResult, StructureSubject } from '../store/ops.ts';
import { IdSource, childIndex, textNode, withAttr, withChild } from '../store/tree-edit.ts';
import { wrappedFormulas } from '../workbook/cell-formula.ts';
import { cellKey, rowsBetween, sheetIndex, type RowRecord } from '../workbook/sheet-index.ts';
import { tableRange } from '../workbook/table-index.ts';
import { sheetNameKey, workbookIndex } from '../workbook/workbook-index.ts';
import { decodeXstring, encodeXstring } from '../workbook/xstring.ts';
import {
  contentRejection,
  protectionRejection,
  rangesRejection,
  rowsRejection,
} from './sort-checks.ts';
import { carriers } from './formula-carriers.ts';
import { compareValues, keyContext, keyValue, prepare, type PreparedValue } from './sort-keys.ts';
import { withSortState, type SortStateSpec } from './sort-state.ts';
import { movedFormula, type SortBlock } from './sort-references.ts';
import { workbookReferenceRejection } from './sort-scan.ts';
import { isHiddenRow, zeroHeights } from './record-height.ts';
import { countTableEdit } from './table-edit-work.ts';
import { partsResult, tableTree, xmlPart } from './table-package.ts';
import { rangeRef } from './table-xml.ts';
import type { SortSubject } from './table-op-types.ts';

declare const __XLSX_SHIPPING__: true | undefined;

/** The most records one sort orders. */
export const MAX_SORT_RECORDS = 100_000;
/** The most keys of one sort: `x:sortState` holds at most 64 `x:sortCondition` (18.3.1.92). */
export const MAX_SORT_KEYS = 64;

const no = (
  code: OpRejection['code'],
  subject: string,
  detail: string,
  about?: StructureSubject
): OpResult => ({ ok: false, rejection: { code, subject, detail, ...(about ? { about } : {}) } });
const unchanged = (pkg: XlsxPackage): OpResult => ({
  ok: true,
  pkg,
  inverse: [],
  value: false,
  formula: false,
});

/** Whether the worksheet filter owns the records: the worksheet part holds it. */
const isList = (t: SortSubject): boolean => t.info.partName === t.sheetPart;

/**
 * The column that a key names: by its `@id` in a table, and by its zero-based place in the range
 * of a worksheet filter, as `x:filterColumn/@colId` (`CT_FilterColumn`, 18.3.2.7) names it.
 */
function keyColumn(t: SortSubject, id: number) {
  if (!isList(t)) return t.info.columns.find((c) => c.id === id);
  const [, left, , right] = t.info.range;
  const col = left + id;
  return id >= 0 && col <= right ? { name: columnLetters(col + 1), col } : undefined;
}

/** The keys as sheet columns, or why they are not keys of the records. */
function keyColumns(
  t: SortSubject,
  keys: unknown
): { id: number; col: number; descending: boolean }[] | OpResult {
  const name = t.info.displayName;
  const field = isList(t) ? 'colId' : 'column';
  if (!Array.isArray(keys) || keys.length === 0 || keys.length > MAX_SORT_KEYS)
    return no('bad-value', name, `a sort takes 1 to ${MAX_SORT_KEYS} keys`);
  const out: { id: number; col: number; descending: boolean }[] = [];
  const seen = new Set<number>();
  for (const key of keys as readonly (Readonly<Record<string, unknown>> | null)[]) {
    const id = typeof key === 'object' && key !== null ? key[field] : undefined;
    if (
      !key ||
      !Number.isInteger(id) ||
      (key.descending !== undefined && typeof key.descending !== 'boolean') ||
      Object.keys(key).some((k) => k !== field && k !== 'descending')
    )
      return no(
        'bad-value',
        name,
        `a key is a \`${field}\` and an optional \`descending\` boolean`
      );
    const column = keyColumn(t, id as number);
    if (!column) return no('table-unknown', `${name}[#${String(id)}]`, 'no column has that id');
    if (seen.has(id as number))
      return no('bad-value', `${name}[${column.name}]`, 'a column is a key only once');
    seen.add(id as number);
    out.push({ id: id as number, col: column.col, descending: key.descending === true });
  }
  return out;
}

// Every absent row has only blank keys. Blank records sort last, including
// explicit rows with formatting or other values. Preserve each one's rank among
// those gaps without constructing the missing rows.
interface Placement {
  record: RowRecord;
  to: number;
}
interface Keyed {
  record: RowRecord;
  keys: PreparedValue[];
}
const KEY_LIMIT = 250_000;
const TEXT_LIMIT = 8_000_000;
const COMPARE_LIMIT = 64_000_000;
const workLimit = Symbol('comparison work');

function recordOrder(
  values: Keyed[],
  blanks: Placement[],
  keys: readonly { readonly descending: boolean }[],
  top: number
): Placement[] | undefined {
  let remaining = COMPARE_LIMIT;
  try {
    values.sort((a, b) => {
      if (typeof __XLSX_SHIPPING__ === 'undefined') countTableEdit('sortComparisons');
      for (let k = 0; k < keys.length; k++) {
        const left = a.keys[k]!,
          right = b.keys[k]!;
        remaining -= 1 + Math.min(left.text.length, right.text.length);
        if (remaining < 0) throw workLimit;
        const d = compareValues(left, right, keys[k]!.descending);
        if (d !== 0) return d;
      }
      return a.record.row - b.record.row;
    });
  } catch (e) {
    if (e === workLimit) return undefined;
    throw e;
  }
  const order = values.map(({ record }, i) => ({ record, to: top + i }));
  for (const { record, to } of blanks) order.push({ record, to: to + values.length });
  return order;
}

/** The record row `row` moved to sheet row `to`, with each cell and formula of its record. */
function movedRow(
  row: Element,
  to: number,
  formulas: ReadonlyMap<Element, string>,
  ids: IdSource
): Element {
  const children = row.children.map((n): Node => {
    if (n.type !== 'element' || n.kind !== 'cell') return n;
    const ref = attr(n, 'r');
    let cell = ref === undefined ? n : withAttr(n, 'r', retarget(ref, to));
    const text = formulas.get(n);
    if (text !== undefined) {
      const f = child(cell, 'x:f')!;
      cell = withChild(cell, childIndex(cell, f), { ...f, children: [textNode(ids, text)] });
    }
    return cell;
  });
  return { ...withAttr(row, 'r', String(to + 1)), children };
}

/** `ref` (one cell) at the 0-based sheet row `to`, with the same column. */
function retarget(ref: string, to: number): string {
  const box = tableRange(ref);
  return box ? formatCellRef({ row: to, col: box[1] }) : ref;
}

/** The key of the table part of `t` in the package. */
const partKey = (pkg: XlsxPackage, t: SortSubject) =>
  equivalentPartName(pkg, t.info.partName) ?? t.info.partName;

/** The table part with the sort state `spec`, when the state changes, or why it cannot hold it. */
function tableWithState(
  pkg: XlsxPackage,
  t: SortSubject,
  spec: SortStateSpec
): Map<string, PackagePart> | OpResult {
  const key = partKey(pkg, t);
  const tree = tableTree(pkg, key);
  if ('code' in tree) return { ok: false, rejection: tree };
  const state = withSortState(tree, spec);
  if (typeof state === 'string') return no('table-unverified', t.info.displayName, state);
  return new Map(state ? [[key, xmlPart(state)]] : []);
}

/**
 * Sort the records of `t`: a resolved table, or the filter of a worksheet. With `moveHidden`
 * false, an order that changes is refused while a record is hidden or has no height.
 */
export function sortRecords(
  pkg: XlsxPackage,
  t: SortSubject,
  keys: unknown,
  caseSensitive: unknown = false,
  moveHidden = true
): OpResult {
  const { info } = t;
  if (typeof caseSensitive !== 'boolean')
    return no('bad-value', info.displayName, '`caseSensitive` is a boolean');
  const columns = keyColumns(t, keys);
  if (!Array.isArray(columns)) return columns;
  const list = isList(t);
  const ownFilter: StructureSubject = list
    ? { kind: 'filter', name: t.sheetName, range: rangeRef(info.range) }
    : { kind: 'table-filter', name: info.displayName };
  // `x:sortState` (18.3.1.92) "preserves the AutoFilter sort state": it names the last order.
  if (list && info.filter?.sort)
    return no(
      'table-unverified',
      info.displayName,
      'the worksheet filter holds a sort state, which would describe an old order',
      ownFilter
    );
  const data = info.dataRows;
  if (!data) return unchanged(pkg);
  const [top, bottom] = data;
  const index = workbookIndex(pkg);
  const part = xmlPartOf(pkg, t.sheetPart);
  if (!index || !part)
    return no('table-unverified', t.sheetName, 'the workbook or the worksheet does not read');
  // x:sheet/@name (CT_Sheet, ECMA-376 Part 1, 18.2.19) is a unique ST_Xstring (22.9.2.19).
  // The index keeps the spelling in the file. Compare references with the decoded name.
  const sheetName = decodeXstring(t.sheetName);
  const sheetOrder = new Map(index.sheets.map((s, i) => [sheetNameKey(decodeXstring(s.name)), i]));
  if (sheetOrder.size !== index.sheets.length)
    return no('table-unverified', t.sheetName, 'the workbook has duplicate sheet names');
  const block: SortBlock = {
    sheet: sheetNameKey(sheetName),
    table: list ? undefined : sheetNameKey(info.displayName),
    top,
    bottom,
    left: info.range[1],
    right: info.range[3],
    order: sheetOrder,
  };
  // A worksheet filter (CT_AutoFilter, 18.3.1.2) hides a whole
  // row (CT_Row, 18.3.1.73), even outside its own columns. The owner of
  // the records is exempt by identity, and nothing inside it is.
  const owned = list ? child(part.root, 'x:autoFilter') : undefined;
  for (const { el } of carriers(
    part.root,
    (e) => e.local === 'autoFilter' || e.local === 'sortState',
    undefined,
    (e) => e.local === 'sheetData'
  )) {
    if (el === owned) continue;
    const range = tableRange(attr(el, 'ref'));
    if (!range || (range[0] <= bottom && range[2] >= top))
      return no(
        'table-unverified',
        t.sheetName,
        'a worksheet filter or sort can depend on the order of the records',
        { kind: 'filter', name: t.sheetName }
      );
  }
  const cells = sheetIndex(part);
  const refused =
    protectionRejection(part.root, block, t.sheetName) ??
    rowsRejection(cells, block, t.sheetName) ??
    rangesRejection(part, block, t.sheetName) ??
    contentRejection(pkg, t.sheetPart, part.root, block, t.sheetName);
  if (refused) return { ok: false, rejection: refused };

  // The sort state of the table after the sort (18.3.1.92, 18.3.1.91).
  const spec: SortStateSpec = {
    ref: rangeRef([top, block.left, bottom, block.right]),
    caseSensitive,
    conditions: columns.map((k) => ({
      ref: rangeRef([top, k.col, bottom, k.col]),
      descending: k.descending,
    })),
  };
  const written = list ? new Map<string, PackagePart>() : tableWithState(pkg, t, spec);
  if ('ok' in written) return written;
  const tableChange: Map<string, PackagePart> = written;

  // Only existing x:row elements (CT_Row, ECMA-376 Part 1, 18.3.1.73)
  // need keys. A repeated shared string still costs its length on every read.
  const ctx = keyContext(pkg, index);
  const values: Keyed[] = [],
    blanks: Placement[] = [];
  let units = TEXT_LIMIT;
  // The records that the user does not see, for the question of a worksheet filter.
  const flat = moveHidden ? undefined : zeroHeights(part.root);
  let unseen = 0;
  const tooLarge = () =>
    no('range-too-large', info.displayName, 'the sort exceeds the record, key or text work limit');
  for (const record of rowsBetween(cells, top, bottom) ?? []) {
    const size = values.length + blanks.length + 1;
    if (size > MAX_SORT_RECORDS || size * columns.length > KEY_LIMIT) return tooLarge();
    if (typeof __XLSX_SHIPPING__ === 'undefined') countTableEdit('sortRecords');
    if (flat && (isHiddenRow(record.el) || flat(record.el))) unseen += 1;
    const row: PreparedValue[] = [];
    let blank = true;
    for (const key of columns) {
      if (typeof __XLSX_SHIPPING__ === 'undefined') countTableEdit('sortKeyCells');
      const cell = cells.cells.get(cellKey(record.row, key.col))?.el;
      const value = keyValue(cell, ctx);
      if (typeof value === 'string')
        return no(
          'table-unverified',
          `${t.sheetName}!${formatCellRef({ row: record.row, col: key.col })}`,
          value
        );
      if (value.kind !== 'blank') blank = false;
      if (value.kind === 'text' && value.text.length > units) return tooLarge();
      const prepared = prepare(value, caseSensitive);
      units -= Math.max(value.kind === 'text' ? value.text.length : 0, prepared.text.length);
      if (units < 0) return tooLarge();
      row.push(prepared);
    }
    if (blank) blanks.push({ record, to: record.row - values.length });
    else values.push({ record, keys: row });
  }
  const order = recordOrder(values, blanks, columns, top);
  if (!order) return tooLarge();
  const result = ordered();
  // The criteria are the last check. So a refusal that names the filter means that the sort can
  // apply after a clear, and no other cause waits behind it.
  if (result.ok && info.filter?.columns.some((c) => c.criterion !== 'none')) {
    return no(
      'table-unverified',
      info.displayName,
      'the filter has criteria; a sort keeps its rows only after the filter is cleared',
      ownFilter
    );
  }
  // Nothing refuses the order now, so this is a question and not a cause: the caller can ask the
  // user, who does not see the records with a hidden flag or with no height (`x:row/@hidden` and
  // `@ht`, 18.3.1.73), and sort again.
  if (result.ok && result.pkg !== pkg && unseen > 0)
    return no(
      'table-destructive',
      info.displayName,
      `${unseen} of the records are hidden or have no height, and the sort moves them too; the op needs \`confirm: "move-hidden-rows"\``,
      ownFilter
    );
  return result;

  function ordered(): OpResult {
    if (order!.every(({ record, to }) => record.row === to))
      return tableChange.size === 0 ? unchanged(pkg) : partsResult(pkg, tableChange, false);
    const references = workbookReferenceRejection(pkg, index!, block, sheetName);
    if (references) return { ok: false, rejection: references };
    return moved(pkg, t, part!, order!, block, tableChange);
  }
}

/** The sheet with the records in `order`, as an op result, or a refusal of a formula. */
function moved(
  pkg: XlsxPackage,
  t: SortSubject,
  part: XmlPart,
  order: readonly Placement[],
  block: SortBlock,
  tableChange: ReadonlyMap<string, PackagePart>
): OpResult {
  const cells = sheetIndex(part);
  const sheetData = child(part.root, 'x:sheetData');
  if (!sheetData) return unchanged(pkg);
  const ids = new IdSource(part);
  const formulas = new Map<Element, string>();
  // The moved rows, in sheet order, as the target positions ascend.
  const rows: Element[] = [];
  const old = new Set<Element>();
  let movedFormulas = false;
  const bounds = { top: Infinity, bottom: -1, left: Infinity, right: -1 };
  for (const { record, to } of order) {
    const { row: from, el: row } = record;
    old.add(row);
    for (const c of record.cells) {
      const where = `${t.sheetName}!${formatCellRef({ row: c.row, col: c.col })}`;
      if (wrappedFormulas(c.el).length > 0)
        return no('table-unverified', where, 'a record cell holds a formula in an alternate form');
      bounds.top = Math.min(bounds.top, to);
      bounds.bottom = Math.max(bounds.bottom, to);
      bounds.left = Math.min(bounds.left, c.col);
      bounds.right = Math.max(bounds.right, c.col);
      const f = child(c.el, 'x:f');
      if (!f) continue;
      // CT_CellFormula (18.3.1.40) has simple content. Replacing
      // its text must never delete an extension nested in the formula.
      if (f.children.some((n) => n.type !== 'text'))
        return no('table-unverified', where, 'a record formula holds unknown content');
      const type = attr(f, 't');
      if (type !== undefined && type !== 'normal')
        return no(
          'table-unverified',
          where,
          'a record cell holds a shared, array or data table formula'
        );
      // x:f uses ST_Formula (18.18.35), a restriction of ST_Xstring (22.9.2.19).
      // Only encode a formula again when a reference moves.
      const formula = decodeXstring(textOf(f));
      const next = movedFormula(formula, block.sheet, from, to, block);
      if ('reason' in next) return no('table-unverified', where, next.reason);
      if (from !== to) movedFormulas = true;
      if (next.text !== formula) formulas.set(c.el, encodeXstring(next.text));
    }
    if (typeof __XLSX_SHIPPING__ === 'undefined' && from !== to) countTableEdit('sortRowsMoved');
    rows.push(movedRow(row, to, formulas, ids));
  }
  // The rows of the records are contiguous in sheet order (the index has no problem), so the
  // moved rows take the place of the first of them.
  const children: Node[] = [];
  // After sorting, an empty last record may have no x:row at all. Give
  // its implicit successor a position so it cannot become a table row.
  // CT_Row/@r and CT_Cell/@r are optional (18.3.1.73 and 18.3.1.4).
  const successor = cells.rows.get(block.bottom + 1);
  const pin = successor && attr(successor, 'r') === undefined && order.at(-1)?.to !== block.bottom;
  let placed = false;
  for (const n of sheetData.children) {
    if (n.type === 'element' && old.has(n)) {
      if (!placed) for (const r of rows) children.push(r);
      placed = true;
    } else if (pin && n === successor)
      children.push(withAttr(successor, 'r', String(block.bottom + 2)));
    else children.push(n);
  }
  const root = withChild(part.root, childIndex(part.root, sheetData), { ...sheetData, children });
  let next: XmlPart = { ...part, root, nextId: ids.next };
  // `x:dimension` (18.3.1.35) still holds every cell: a record can move to a row it did not hold.
  if (bounds.bottom >= 0)
    for (const [row, col] of [
      [bounds.top, bounds.left],
      [bounds.bottom, bounds.right],
    ] as const)
      next = widenDimension(next, row, col)?.part ?? next;
  const changes = new Map(tableChange);
  changes.set(t.sheetPart, xmlPart(next));
  const result = partsResult(pkg, changes, true);
  return result.ok ? { ...result, formula: result.formula || movedFormulas } : result;
}
