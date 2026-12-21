// The table guard of every transaction (change `workbook-table-editing`, task 2.1). After the
// touched-part checks, the store calls it with the parts that the transaction changed.
//
// - A header cell is the name of its column (`x:tableColumn/@name`, `CT_TableColumn`, ECMA-376
//   Part 1, 18.5.1.3: the name "is what shall be displayed in the header row"). A change of a
//   header cell to other text than the name of its column is refused with `table-header`
//   (`headerEditRejection`). `renameTableColumn` changes both together, so it passes.
// - A table holds no merged cell. A new `x:mergeCell` (`CT_MergeCell`, 18.3.1.54) that meets a
//   table range is refused with `table-overlap`, so a merge cannot drop the values of records
//   or break a header row. A merged range that the file already had is not refused.
//
// Work. The guard checks the changed worksheets. It checks each x:tableParts list
// (CT_TableParts, 18.3.1.95) against its relationship part once per pair. For a part with
// tables, the guard finds each table part through `x:tablePart/@r:id` (`CT_TablePart`,
// 18.3.1.94) and takes its range and header row from `tablePartPlace`, which keeps them with the
// part object: no table part is read again and no table index is built. It then asks whether
// the edit changed a header row: from the changed rows that the edit recorded
// (`workbook/row-delta.ts`), or else by the identity of the `x:row` element (`CT_Row`,
// 18.3.1.73) in both revisions, as an edit shares each node that it does not change. Only a
// sheet whose header row changed, or whose tables changed, goes to `headerEditRejection`. So an
// edit of records reads no header cell and no other sheet or table. Where the guard itself
// compares the header cells of a table (a wrapped list, or ambiguous columns), it reads only the
// cells that the header row holds before or after the edit (`guardHeaderCells`), and compares
// their values and their number formats (`sameValue`).
//
// Markup Compatibility (ECMA-376 Part 3: `mc:AlternateContent`, 7.5; `mc:ProcessContent`, 7.3)
// can make the table list of a sheet, or the columns of a table, depend on the consumer. The
// table index reads only a plain list. For an ambiguous or incomplete list, the guard places every table that a
// relationship of the sheet names (the type of Part 4, 10.2.21), and refuses conservatively: an
// edit that changes the list, the relationships or a table part (`table-unverified`), a change of
// a header cell of a table (`table-unverified`, as the column names cannot be compared), and a
// new merged range that meets a table (`table-overlap`). An edit of records passes, and the list
// stays as it was. A table whose `x:table` or `x:tableColumns` holds such content gets the same
// refusal for a change of its header cells, on any sheet.
//
// Undo and redo put back parts of an earlier revision, which passed this guard when they were
// made, so the store does not call it for them.

import {
  partOf,
  relationshipsOf,
  relsPartName,
  xmlPartOf,
  type XlsxPackage,
} from '../package/package.ts';
import type { Element, XmlPart } from '../package/tree.ts';
import { attr, child, children } from '../package/query.ts';
import type { OpRejection } from '../store/ops.ts';
import { rangesMeet, tablePartPlace, type TablePlace } from '../workbook/table-definition.ts';
import { collapseId, sheetTables, tableRange, type TableRange } from '../workbook/table-index.ts';
import { rowDeltaOf } from '../workbook/row-delta.ts';
import {
  rowRecordOf,
  sheetIndex,
  type CellEntry,
  type RowRecord,
} from '../workbook/sheet-index.ts';
import { lowerBoundInt } from '../workbook/row-trie.ts';
import { NS } from '../package/namespaces.ts';
import { TABLE_REL } from '../workbook/table-types.ts';
import { holdsTableList } from './list-children.ts';
import { tableListProblem, writtenTableIds } from './table-links.ts';
import { tableChecks } from './checks.ts';
import { sameNumberFormat } from './validate-headers.ts';
import { countTableEdit } from './table-edit-work.ts';
import type { TableChecks } from './table-op-types.ts';

declare const __XLSX_SHIPPING__: true | undefined; // `true` in the package build

/**
 * The places of the tables of a changed worksheet part, or `undefined` when the edit changed
 * the tables themselves (the `x:tableParts` element, the relationships part, a table part) or a
 * table cannot be placed. Then the header check reads the sheet in full.
 */
function unchangedPlaces(
  before: XlsxPackage,
  after: XlsxPackage,
  name: string,
  oldRoot: Element | undefined,
  tableParts: Element
): TablePlace[] | undefined {
  if (!oldRoot || child(oldRoot, 'x:tableParts') !== tableParts) return undefined;
  const rels = relsPartName(name);
  if (before.parts.get(rels) !== after.parts.get(rels)) return undefined;
  // `@Id` is an `xsd:ID` (Part 2, 6.5.3.4), compared after its whitespace collapses; an id that
  // two relationships share cannot be placed.
  const byId = new Map<string, string | undefined>();
  for (const r of relationshipsOf(after, name)) {
    const id = collapseId(r.id);
    if (byId.has(id)) return undefined;
    byId.set(id, r.target);
  }
  const out: TablePlace[] = [];
  for (const el of children(tableParts, 'x:tablePart')) {
    const target = byId.get(attr(el, 'r:id') ?? '');
    const part = target === undefined ? undefined : after.parts.get(target);
    if (!part || part !== before.parts.get(target!)) return undefined;
    const place = tablePartPlace(part);
    if (!place) return undefined;
    out.push(place);
  }
  return out;
}

/** Whether the edit from `old` to `now` changed one of the zero-based `rows`. */
function rowsChanged(old: XmlPart, now: XmlPart, rows: readonly number[]): boolean {
  if (rows.length === 0) return false;
  const delta = rowDeltaOf(now);
  if (!('miss' in delta) && delta.previous === old) {
    const changed = new Set(delta.changes.map((c) => c.row - 1));
    return rows.some((r) => changed.has(r));
  }
  const was = sheetIndex(old).rows;
  const is = sheetIndex(now).rows;
  return rows.some((r) => was.get(r) !== is.get(r));
}

/**
 * Whether two revisions of a cell (`x:c`, `CT_Cell`, 18.3.1.4) store and show the same value:
 * the same `@t`, the same child nodes, and the same number format of its `@s` (18.8.30,
 * `sameNumberFormat`). A number format can hide or decorate the stored text, so a change of it
 * counts as a change of the header, as it does for a plain table list, which compares the shown
 * caption with the column name. A change of the font or the fill keeps the number format, so a
 * bold header passes. Any write of the value, also of the same text, makes new nodes and counts
 * as a change.
 */
function sameValue(
  before: XlsxPackage,
  after: XlsxPackage,
  a: Element | undefined,
  b: Element | undefined
): boolean {
  if (a === b) return true;
  if (!a || !b || attr(a, 't') !== attr(b, 't') || a.children.length !== b.children.length)
    return false;
  return a.children.every((n, i) => n === b.children[i]) && sameNumberFormat(before, a, after, b);
}

/** The cells of `record` from column `left` to `right`, in column order. */
function cellsBetween(record: RowRecord | undefined, left: number, right: number): CellEntry[] {
  const out: CellEntry[] = [];
  if (!record) return out;
  for (let i = lowerBoundInt(record.cols, left); i < record.cols.length; i += 1) {
    if (record.cols[i]! > right) break;
    out.push(record.byCol[i]!);
  }
  return out;
}

/**
 * Whether the edit from `old` to `now` changed the value of a header cell of `place`. A column
 * with no cell in either revision has no value to change, so only the cells that the header row
 * holds in one of them are compared: the work is in the cells that exist, never in the width of
 * the range that the table part names.
 */
function headerCellsChanged(
  before: XlsxPackage,
  after: XlsxPackage,
  old: XmlPart,
  now: XmlPart,
  place: TablePlace
): boolean {
  const row = place.headerRow;
  if (row === undefined || !rowsChanged(old, now, [row])) return false;
  const [left, right] = [place.range[1], place.range[3]];
  const was = cellsBetween(rowRecordOf(sheetIndex(old), row), left, right);
  const is = cellsBetween(rowRecordOf(sheetIndex(now), row), left, right);
  let i = 0;
  let j = 0;
  while (i < was.length || j < is.length) {
    const a = was[i];
    const b = is[j];
    const col = Math.min(a?.col ?? Infinity, b?.col ?? Infinity);
    const oldCell = a?.col === col ? was[i++] : undefined;
    const newCell = b?.col === col ? is[j++] : undefined;
    if (typeof __XLSX_SHIPPING__ === 'undefined') countTableEdit('guardHeaderCells');
    if (!sameValue(before, after, oldCell?.el, newCell?.el)) return true;
  }
  return false;
}

/** The first new merged range of the edit that meets one of `tables`, as a refusal. */
function mergeRejection(
  name: string,
  old: Element | undefined,
  now: Element,
  tables: readonly { readonly displayName: string; readonly range: TableRange }[]
): OpRejection | undefined {
  const merges = child(now, 'x:mergeCells');
  const oldMerges = child(old, 'x:mergeCells');
  if (!merges || merges === oldMerges) return undefined;
  const had = new Set(children(oldMerges, 'x:mergeCell').map((m) => attr(m, 'ref')));
  for (const m of children(merges, 'x:mergeCell')) {
    const ref = attr(m, 'ref');
    if (had.has(ref)) continue;
    const range = tableRange(ref);
    const table = range && tables.find((t) => rangesMeet(t.range, range));
    if (table)
      return {
        code: 'table-overlap',
        subject: `${ref} (${table.displayName})`,
        detail: `${name}: a merged range would meet the table ${table.displayName}`,
      };
  }
  return undefined;
}

const unverified = (name: string, detail: string): OpRejection => ({
  code: 'table-unverified',
  subject: name,
  detail: `${name}: ${detail}`,
});

/** The children of a worksheet root that are or hold a table list, in order. */
const listElements = (root: Element): Element[] =>
  root.children.filter(
    (c): c is Element =>
      c.type === 'element' && ((c.ns === NS.x && c.local === 'tableParts') || holdsTableList(c))
  );

/**
 * The guard of a worksheet with an ambiguous or incomplete table list (`why`). It places
 * every table that a relationship of the sheet names, as the list cannot say which it names.
 */
function wrappedRejection(
  before: XlsxPackage,
  after: XlsxPackage,
  name: string,
  old: XmlPart | undefined,
  now: XmlPart,
  why: string
): OpRejection | undefined {
  if (!old) return unverified(name, `${why}, and the edit makes the sheet`);
  const was = listElements(old.root);
  const is = listElements(now.root);
  if (was.length !== is.length || was.some((e, i) => e !== is[i]))
    return unverified(name, `${why}, and the edit changes it`);
  const rels = relsPartName(name);
  const relsPart = partOf(after, rels);
  if (partOf(before, rels) !== relsPart || (relsPart && relsPart.kind !== 'xml'))
    return unverified(name, `${why}, and its relationships are changed or cannot be read`);
  const places: TablePlace[] = [];
  for (const r of relationshipsOf(after, name)) {
    if (r.type !== TABLE_REL) continue;
    const part = r.target === undefined ? undefined : after.parts.get(r.target);
    if (!part || part !== before.parts.get(r.target!))
      return unverified(name, `${why}, and its table ${r.id} is missing or changed`);
    const place = tablePartPlace(part);
    if (!place) return unverified(name, `${why}, and its table ${r.id} cannot be read`);
    places.push(place);
  }
  if (relsPart && writtenTableIds(relsPart.xml).length !== places.length)
    return unverified(name, `${why}, and a table relationship cannot be resolved`);
  if (typeof __XLSX_SHIPPING__ === 'undefined') {
    countTableEdit('guardWrapped');
    countTableEdit('guardTables', places.length);
  }
  for (const p of places)
    if (headerCellsChanged(before, after, old, now, p))
      return unverified(name, `${why}, and the edit changes a header cell of ${p.displayName}`);
  return mergeRejection(name, old.root, now.root, places);
}

/** Why a transaction from `before` to `after`, which changed `parts`, breaks a table. */
export function tableGuardRejection(
  before: XlsxPackage,
  after: XlsxPackage,
  parts: readonly string[],
  checks: TableChecks = tableChecks()
): OpRejection | undefined {
  const sheets: string[] = [];
  for (const name of parts) {
    const part = xmlPartOf(after, name);
    if (part?.root.kind !== 'worksheet') continue;
    const old = xmlPartOf(before, name);
    const why = tableListProblem(after, part) ?? (old && tableListProblem(before, old));
    if (why) {
      if (typeof __XLSX_SHIPPING__ === 'undefined') countTableEdit('guardSheets');
      const r = wrappedRejection(before, after, name, old, part, why);
      if (r) return r;
      continue;
    }
    const tableParts = child(part.root, 'x:tableParts');
    if (!tableParts && !child(old?.root, 'x:tableParts')) {
      if (typeof __XLSX_SHIPPING__ === 'undefined') countTableEdit('guardSkips');
      continue;
    }
    if (typeof __XLSX_SHIPPING__ === 'undefined') countTableEdit('guardSheets');
    const places = tableParts ? unchangedPlaces(before, after, name, old?.root, tableParts) : [];
    if (typeof __XLSX_SHIPPING__ === 'undefined' && places)
      countTableEdit('guardTables', places.length);
    // A sheet whose tables changed (a table op), or that lost them, gets the full check.
    if (!places || !old) sheets.push(name);
    else {
      for (const p of places)
        if (p.ambiguous && headerCellsChanged(before, after, old, part, p))
          return unverified(
            name,
            `${p.ambiguous}, and the edit changes a header cell of ${p.displayName}`
          );
      const headers = places.flatMap((p) => (p.headerRow === undefined ? [] : [p.headerRow]));
      if (rowsChanged(old, part, headers)) sheets.push(name);
    }
    // A transaction that changed the tables and the merges reads the index of the sheet.
    const merges = child(part.root, 'x:mergeCells');
    if (!merges || merges === child(old?.root, 'x:mergeCells')) continue;
    const r = mergeRejection(name, old?.root, part.root, places ?? sheetTables(after, name).tables);
    if (r) return r;
  }
  return sheets.length > 0 ? checks.headerEditRejection(before, after, sheets) : undefined;
}
