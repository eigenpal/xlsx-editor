// The table ops of `WorkbookDocumentStore.transact` (change `workbook-table-editing`, task 2.1):
// create a table from a range, resize it, append records, rename the table or a column, convert it
// to a range, and delete it with its values. Each op resolves its table and calls the checks
// (`checks.ts`) before it builds any part, and returns one result whose inverse is a
// `restoreParts` (with the inverse of its cell write, when it writes cells). The store then
// checks the touched parts and the header rows (`header-guard.ts`) before it commits.
//
// Every op sets the value flag: a formula that names the table, or a range that its records
// move into, can read a different result after the op, so a workbook with formulas is marked for
// a full calculation on load (design D3), and no cached value is shown as current.
//
// What this version refuses, by design:
// - `hasHeaders: false`: the header row would be a new row, a structural move.
// - A resize that moves the header row or the left column, or any resize or append of a table
//   with a totals row or a sort state: their cells or references would move.
// - A resize that drops a column with a formula, a totals setting, a filter or an extension.
// - Any reference that names what the op changes (`tableReferenceRejection`): no structured
//   reference is rewritten. A reference that names nothing now and would name the table after
//   the op refuses too: a reference to a new table, or to a column that a resize adds.
// - Removing a table part with relationships of its own (`removeTablePart`).
// - Any op on a workbook whose sheet list (`x:sheets`, 18.2.20) depends on Markup Compatibility
//   (`sheetListAmbiguity`): the checks could miss the tables and formulas of a sheet.
// - A resize that takes out a row that a filter of the session hides, and a resize or an append
//   past the filter limit while such a row exists (`filter.ts`, `filterRowsRejection`).
// - Removing a table while a filter of the session hides some of its rows
//   (`filter-scope.ts`, `filterRemovalRejection`). Rows hidden at open stay hidden.
//
// The filter ops (`setTableFilter`, `clearTableFilter`, `reapplyTableFilter`, task 2.3) are in
// `filter.ts`. They take the hidden attributes created in this session
// (`filter-baseline.ts`), which the store gives through `applyOps`.
//
// ECMA-376 Part 1: `x:table` (`CT_Table`, 18.5.1.2), `x:tableColumn` (`CT_TableColumn`,
// 18.5.1.3), `x:tableColumns` (`CT_TableColumns`, 18.5.1.4), `x:autoFilter` (`CT_AutoFilter`,
// 18.3.1.2), `x:calculatedColumnFormula` and `x:totalsRowFormula` (`CT_TableFormula`, 18.5.1.1,
// 18.5.1.6), and the grid of 18.17.5.1.

import { MAX_ROWS, formatCellRef } from '../cell-ref.ts';
import {
  contentTypeOf,
  equivalentPartName,
  xmlPartOf,
  type XlsxPackage,
} from '../package/package.ts';
import { sheetListAmbiguity } from './list-children.ts';
import { tableListProblem } from './table-links.ts';
import { setCellValues } from '../store/cell-batch.ts';
import { clearRange } from '../store/clear-range.ts';
import type { OpRejection, OpResult } from '../store/ops.ts';
import { sheetIndex } from '../workbook/sheet-index.ts';
import { sheetByName, workbookIndex } from '../workbook/workbook-index.ts';
import { tableRange, type TableRange } from '../workbook/table-index.ts';
import { tablePartPlace } from '../workbook/table-definition.ts';
import { tableContentTypeTest } from '../workbook/table-types.ts';
import { tableChecks } from './checks.ts';
import { applyFilterOp, filterRowsRejection } from './filter.ts';
import { filterRemovalRejection, withoutTableFilter } from './filter-scope.ts';
import type { FilterBaseline } from './filter-baseline.ts';
import { sortRecords } from './sort.ts';
import { countTableEdit } from './table-edit-work.ts';
import {
  addTablePart,
  chain,
  partsResult,
  removeTablePart,
  tableTree,
  xmlPart,
} from './table-package.ts';
import type { ResolvedTable, TableChecks, TableOp } from './table-op-types.ts';
import { editTable, freeIds, newTableXml, rangeRef, type TableEdit } from './table-xml.ts';

declare const __XLSX_SHIPPING__: true | undefined; // `true` in the package build

export { isTableOp } from './table-op-names.ts';

/** The longest column name that a rename writes: the 255 characters of the guidance of 18.17.2.5. */
export const MAX_TABLE_NAME = 255;

const no = (rejection: OpRejection): OpResult => ({ ok: false, rejection });
const refusal = (code: OpRejection['code'], subject: string, detail: string): OpResult =>
  no({ code, subject, detail });
const isRejection = (r: unknown): r is OpRejection =>
  typeof r === 'object' && r !== null && 'code' in r;
const same = (a: TableRange, b: TableRange) =>
  a[0] === b[0] && a[1] === b[1] && a[2] === b[2] && a[3] === b[3];
const unchanged = (pkg: XlsxPackage): OpResult => ({
  ok: true,
  pkg,
  inverse: [],
  value: false,
  formula: false,
});

/**
 * Apply one table op. `checks` is the production set; tests may give their own. `baseline` gives
 * the visibility marks of this session. Without these marks a filter operation
 * treats every hidden row as hidden at open.
 */
export function applyTableOp(
  pkg: XlsxPackage,
  op: TableOp,
  checks: TableChecks = tableChecks(),
  baseline?: FilterBaseline
): OpResult {
  const r = applyOne(pkg, op, checks, baseline);
  if (typeof __XLSX_SHIPPING__ === 'undefined') countTableEdit(r.ok ? 'appliedOps' : 'refusedOps');
  return r;
}

/**
 * Why a table op cannot act on the worksheet `sheetPart`, before it builds any part:
 * - its table list depends on Markup Compatibility or omits a table relationship.
 *   The range checks could miss a table (`table-unverified`).
 * - its cell index has a problem (`workbook/sheet-index.ts`), such as rows or cells in a wrapper
 *   that `mc:ProcessContent` unwraps (ECMA-376 Part 3, 7.3 and 9.2) or a duplicate cell. The
 *   index then does not place each cell, so a clear, a header write or a formula check could
 *   miss one (`invalid-sheet`, as `validate-range.ts` refuses a new range on such a sheet).
 */
function listBlocker(pkg: XlsxPackage, sheet: string, sheetPart: string): OpResult | undefined {
  const part = xmlPartOf(pkg, sheetPart);
  const why = part ? tableListProblem(pkg, part) : 'the worksheet cannot be read';
  if (why) return refusal('table-unverified', sheet, `${sheetPart}: ${why}`);
  const problem = sheetIndex(part!).problems[0];
  return problem
    ? refusal('invalid-sheet', sheet, `${sheet}: ${problem.code} at ${problem.at ?? '?'}`)
    : undefined;
}

/**
 * Why no table op can act on the workbook: its sheet list depends on Markup Compatibility
 * (`sheetListAmbiguity`), so the name checks and the reference checks could miss a sheet.
 */
function workbookBlocker(pkg: XlsxPackage): OpResult | undefined {
  const index = workbookIndex(pkg);
  const root = index ? xmlPartOf(pkg, index.mainPart)?.root : undefined;
  const why = root ? sheetListAmbiguity(root) : undefined;
  return why
    ? refusal('table-unverified', index!.mainPart, `${index!.mainPart}: ${why}`)
    : undefined;
}

function applyOne(
  pkg: XlsxPackage,
  op: TableOp,
  checks: TableChecks,
  baseline: FilterBaseline | undefined
): OpResult {
  const workbook = workbookBlocker(pkg);
  if (workbook) return workbook;
  if (op.op === 'createTable') return createTable(pkg, op, checks);
  const t = checks.resolveTable(pkg, op.sheet, op.table);
  if (isRejection(t)) return no(t);
  const blocked = listBlocker(pkg, t.sheetName, t.sheetPart);
  if (blocked) return blocked;
  switch (op.op) {
    case 'resizeTable':
      return resizeTable(pkg, t, op.ref, checks, baseline);
    case 'appendTableRows':
      return appendRows(pkg, t, op.count, checks, baseline);
    case 'renameTable':
      return renameTable(pkg, t, op.name, checks);
    case 'renameTableColumn':
      return renameColumn(pkg, t, op.column, op.name, checks);
    case 'convertTableToRange':
      return removeTable(pkg, t, false, checks, baseline);
    case 'deleteTable':
      if (op.confirm !== 'delete-values')
        return refusal(
          'table-destructive',
          t.info.displayName,
          'deleting a table clears its values; the op needs `confirm: "delete-values"`'
        );
      return removeTable(pkg, t, true, checks, baseline);
    case 'sortTable':
      return sortRecords(pkg, t, op.keys, op.caseSensitive);
    case 'showTableRows':
      if (op.confirm !== 'show-hidden-rows')
        return refusal(
          'table-destructive',
          t.info.displayName,
          'the file does not say why the rows are hidden; the op needs `confirm: "show-hidden-rows"`'
        );
      return applyFilterOp(pkg, t, op, baseline);
    case 'setTableFilter':
    case 'clearTableFilter':
    case 'reapplyTableFilter':
      return applyFilterOp(pkg, t, op, baseline);
  }
}

/** The key of a table part in the package. */
const partKey = (pkg: XlsxPackage, t: ResolvedTable) =>
  equivalentPartName(pkg, t.info.partName) ?? t.info.partName;

/** The table part with `edit` applied, as an op result. */
function edited(pkg: XlsxPackage, t: ResolvedTable, edit: TableEdit): OpResult {
  const key = partKey(pkg, t);
  const tree = tableTree(pkg, key);
  if (isRejection(tree)) return no(tree);
  const part = editTable(tree, edit);
  if (typeof part === 'string')
    return refusal('table-unverified', t.info.displayName, `${key}: ${part}`);
  return partsResult(pkg, new Map([[key, xmlPart(part)]]), true);
}

function createTable(
  pkg: XlsxPackage,
  op: Extract<TableOp, { op: 'createTable' }>,
  checks: TableChecks
): OpResult {
  if (typeof op.sheet !== 'string')
    return refusal('bad-value', String(op.name), 'the worksheet is named by a text');
  const index = workbookIndex(pkg);
  const entry = index ? sheetByName(index, op.sheet) : undefined;
  if (!entry)
    return refusal('unknown-sheet', op.sheet, `no sheet is named ${JSON.stringify(op.sheet)}`);
  if (entry.kind !== 'worksheet' || !entry.partName)
    return refusal('table-unverified', op.sheet, 'only a worksheet holds tables');
  const blocked = listBlocker(pkg, op.sheet, entry.partName);
  if (blocked) return blocked;
  if (op.hasHeaders !== true)
    return refusal(
      'table-range-invalid',
      String(op.ref),
      'a table without a header row in its range needs a new row, which would move cells'
    );
  const range = typeof op.ref === 'string' ? tableRange(op.ref) : undefined;
  if (!range) return refusal('bad-reference', String(op.ref), 'the range is not one area of cells');
  if (typeof op.name !== 'string') return refusal('table-name-invalid', '', 'the name is not text');
  const name = checks.tableNameRejection(pkg, op.name);
  if (name) return no(name);
  const area = checks.tableRangeRejection(pkg, entry.partName, range);
  if (area) return no(area);
  const names = checks.headerNames(pkg, entry.partName, range);
  if (isRejection(names)) return no(names);
  if (names.length !== range[3] - range[1] + 1)
    return refusal('table-headers-invalid', op.ref, 'each column of the range needs one header');
  // A formula can name the new table, or a column of it, before it exists (`references.ts`).
  const refs = checks.tableReferenceRejection(
    pkg,
    {
      info: {
        displayName: op.name,
        name: op.name,
        range,
        partName: '',
        columns: names.map((name) => ({ name })),
      },
      sheetPart: entry.partName,
    },
    { kind: 'create' }
  );
  if (refs) return no(refs);
  // `@id` is unique among the tables of the workbook (18.5.1.2), among every table part of the
  // package, also one that no plain `x:tableParts` names (a list inside Markup Compatibility
  // content), which the table index does not read (`freeIds`).
  const used = new Set<number>();
  const isTable = tableContentTypeTest();
  for (const [name, part] of pkg.parts) {
    if (!isTable(contentTypeOf(pkg, name))) continue;
    const place = tablePartPlace(part);
    // An unreadable table part can hold any id, so no id is certain to be free.
    if (!place)
      return refusal('table-unverified', name, 'a table part of the workbook cannot be read');
    if (place.id !== undefined) used.add(place.id);
  }
  const [id] = freeIds(used, 1);
  if (id === undefined) return refusal('table-unverified', op.sheet, 'no table id is free');
  const changes = addTablePart(pkg, entry.partName, () => newTableXml(id, op.name, range, names));
  if (isRejection(changes)) return no(changes);
  return partsResult(pkg, changes, true);
}

/** Why the table cannot change its records: no header row, a totals row, or a sort state. */
function recordsBlocker(t: ResolvedTable): OpRejection | undefined {
  const { info } = t;
  const why =
    info.headerRowCount !== 1
      ? 'the table has no header row of one row'
      : info.totalsRowCount !== 0
        ? 'the table has a totals row, which the edit would move'
        : info.sort || info.filter?.sort
          ? 'the table has a sort state, whose range the edit would change'
          : info.columns.length !== info.range[3] - info.range[1] + 1
            ? 'the table has a column count other than the width of its range'
            : undefined;
  return why ? { code: 'table-unverified', subject: info.displayName, detail: why } : undefined;
}

/**
 * The filter range of `t` for the new table range. `x:filterColumn/@colId` (18.3.2.7) counts from
 * the left of `x:autoFilter/@ref`, so a filter of the file that starts right of the table keeps
 * its left column. Its criteria would otherwise move to other columns.
 */
function filterRangeOf(t: ResolvedTable, range: TableRange): TableRange {
  const filter = t.info.filter;
  return filter?.range && filter.columns.length > 0
    ? [range[0], filter.range[1], range[2], range[3]]
    : range;
}

function resizeTable(
  pkg: XlsxPackage,
  t: ResolvedTable,
  ref: string,
  checks: TableChecks,
  baseline: FilterBaseline | undefined
): OpResult {
  const range = typeof ref === 'string' ? tableRange(ref) : undefined;
  if (!range) return refusal('bad-reference', String(ref), 'the range is not one area of cells');
  const old = t.info.range;
  if (range[0] !== old[0] || range[1] !== old[1])
    return refusal(
      'table-range-invalid',
      rangeRef(range),
      'a resized table keeps its header row and its left column'
    );
  const blocker = recordsBlocker(t);
  if (blocker) return no(blocker);
  if (same(range, old)) return unchanged(pkg);
  const area = checks.tableRangeRejection(pkg, t.sheetPart, range, t);
  if (area) return no(area);
  // `recordsBlocker` refuses a totals row, so the last row of the range is a data row.
  const filtered = filterRowsRejection(pkg, t, range[2], baseline);
  if (filtered) return no(filtered);
  const width = range[3] - range[1] + 1;
  const oldWidth = t.info.columns.length;
  const removed = t.info.columns.slice(width);
  for (const c of removed) {
    const filtered = t.info.filter?.columns.some((f) => f.col === c.col);
    if (
      c.id === undefined ||
      c.calculatedFormula ||
      c.totalsRowFormula ||
      c.totalsRowFunction !== 'none' ||
      c.totalsRowLabel !== undefined ||
      c.extensions ||
      filtered
    )
      return refusal(
        'table-unverified',
        `${t.info.displayName}[${c.name}]`,
        'the resize would drop a column with a formula, a totals setting, a filter or an extension'
      );
  }
  let add: readonly string[] = [];
  if (width > oldWidth) {
    const names = checks.headerNames(pkg, t.sheetPart, range);
    if (isRejection(names)) return no(names);
    // x:tableColumn/@name (CT_TableColumn, ECMA-376 Part 1, 18.5.1.3) stays
    // with its column. The header cells prove uniqueness only if their text
    // agrees with every retained name. Otherwise a new name can duplicate one.
    if (t.info.columns.some((column, i) => names[i] !== column.name))
      return refusal(
        'table-headers-invalid',
        t.info.displayName,
        'a header cell and the name of its column disagree'
      );
    add = names.slice(oldWidth);
  }
  // Every resize: a removed column, an added column, and a formula cell that the new range moves
  // into or out of the table, change what a reference names (`references.ts`).
  const refs = checks.tableReferenceRejection(pkg, t, {
    kind: 'columns',
    removed: removed.map((c) => c.id!),
    range,
    ...(add.length > 0 ? { added: add } : {}),
  });
  if (refs) return no(refs);
  return edited(pkg, t, {
    range,
    filterRange: filterRangeOf(t, range),
    columns: { keep: Math.min(width, oldWidth), add },
  });
}

function appendRows(
  pkg: XlsxPackage,
  t: ResolvedTable,
  count: number,
  checks: TableChecks,
  baseline: FilterBaseline | undefined
): OpResult {
  if (!Number.isInteger(count) || count < 1 || count > MAX_ROWS)
    return refusal('bad-value', t.info.displayName, `${count} is not a count of rows to add`);
  const blocker = recordsBlocker(t);
  if (blocker) return no(blocker);
  const old = t.info.range;
  if (old[2] + count >= MAX_ROWS)
    return refusal(
      'table-range-invalid',
      t.info.displayName,
      'the records would pass the last row'
    );
  const range: TableRange = [old[0], old[1], old[2] + count, old[3]];
  const area = checks.tableRangeRejection(pkg, t.sheetPart, range, t);
  if (area) return no(area);
  const filtered = filterRowsRejection(pkg, t, range[2], baseline);
  if (filtered) return no(filtered);
  const empty = checks.emptyRowsRejection(pkg, t.sheetPart, [old[2] + 1, old[1], range[2], old[3]]);
  if (empty) return no(empty);
  // The new rows: a `#This Row` reference on such a row, on any sheet, would name a table row
  // after the append, as after a resize to the same range (`references.ts`).
  const refs = checks.tableReferenceRejection(pkg, t, { kind: 'columns', removed: [], range });
  if (refs) return no(refs);
  return edited(pkg, t, { range, filterRange: filterRangeOf(t, range) });
}

function renameTable(
  pkg: XlsxPackage,
  t: ResolvedTable,
  name: string,
  checks: TableChecks
): OpResult {
  if (typeof name !== 'string') return refusal('table-name-invalid', '', 'the name is not text');
  if (name === t.info.displayName && name === t.info.name) return unchanged(pkg);
  const invalid = checks.tableNameRejection(pkg, name, t);
  if (invalid) return no(invalid);
  const refs = checks.tableReferenceRejection(pkg, t, { kind: 'rename', to: name });
  if (refs) return no(refs);
  return edited(pkg, t, { name });
}

function renameColumn(
  pkg: XlsxPackage,
  t: ResolvedTable,
  column: number,
  name: string,
  checks: TableChecks
): OpResult {
  const { info } = t;
  if (info.headerRowCount !== 1)
    return refusal('table-unverified', info.displayName, 'the table has no header row of one row');
  const at = info.columns.findIndex((c) => c.id === column);
  if (at < 0)
    return refusal('table-unknown', `${info.displayName}[#${column}]`, 'no column has that id');
  // A column name (CT_TableColumn, 18.5.1.3) does not describe the type, runs
  // or formula of its header cell (CT_Cell, 18.3.1.4). Rewriting the same
  // caption as text would discard them.
  if (name === info.columns[at]!.name) return unchanged(pkg);
  // The name of a column is its header text (18.5.1.3): not blank, unique in the table without
  // regard to case, and no longer than the longest name.
  const folded = typeof name === 'string' ? name.toUpperCase() : '';
  if (
    typeof name !== 'string' ||
    name.trim() === '' ||
    name.length > MAX_TABLE_NAME ||
    info.columns.some((c, i) => i !== at && c.name.toUpperCase() === folded)
  )
    return refusal(
      'table-headers-invalid',
      `${info.displayName}[${info.columns[at]!.name}]`,
      'a column name is a header text that is not blank, at most 255 characters and unique'
    );
  const refs = checks.tableReferenceRejection(pkg, t, { kind: 'column-name', column, to: name });
  if (refs) return no(refs);
  // Refuse to replace an x:f (CT_CellFormula, 18.3.1.40) or an unreadable
  // header. Only this one cell supplies the caption that the op replaces.
  const row = info.range[0];
  const col = info.columns[at]!.col;
  const caption = checks.headerNames(pkg, t.sheetPart, [row, col, row, col]);
  if ('code' in caption) return no(caption);
  const first = edited(pkg, t, { columnName: { index: at, name } });
  if (!first.ok) return first;
  const ref = formatCellRef({ row, col });
  const second =
    setCellValues(first.pkg, [
      { op: 'setCellValue', sheet: t.sheetName, ref, value: { type: 'string', value: name } },
    ]) ??
    no({
      code: 'table-unverified',
      subject: `${t.sheetName}!${ref}`,
      detail: 'the header cell cannot be written',
    });
  return chain(first, second);
}

function removeTable(
  pkg: XlsxPackage,
  t: ResolvedTable,
  clear: boolean,
  checks: TableChecks,
  baseline: FilterBaseline | undefined
): OpResult {
  const refs = checks.tableReferenceRejection(pkg, t, { kind: 'remove' });
  if (refs) return no(refs);
  // Removing x:table (CT_Table, 18.5.1.2) must not strand rows that this
  // session hid by its x:autoFilter (CT_AutoFilter, 18.3.1.2).
  const filtered = filterRemovalRejection(pkg, t, baseline);
  if (filtered) return no(filtered);
  const changes = removeTablePart(pkg, t.sheetPart, partKey(pkg, t), t.info.relId);
  if (isRejection(changes)) return no(changes);
  const sheet = changes.get(t.sheetPart);
  if (sheet?.kind === 'xml')
    changes.set(t.sheetPart, xmlPart(withoutTableFilter(pkg, t, sheet.xml, baseline)));
  const first = partsResult(pkg, changes, true);
  if (!clear || !first.ok) return first;
  return chain(first, clearRange(first.pkg, t.sheetName, rangeRef(t.info.range)));
}
