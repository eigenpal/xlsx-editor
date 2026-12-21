// The table part text of the table ops (change `workbook-table-editing`, task 2.1): a new
// `x:table`, and the edits of an existing one. An edit changes only the attributes and children
// that its op names; every other attribute, child and extension of the part stays as it was.
//
// ECMA-376 Part 1: `x:table` (`CT_Table`, 18.5.1.2) has `@id`, unique among the tables of the
// workbook, `@name` and `@displayName`, and `@ref`, which includes the header and totals rows.
// `x:autoFilter` (`CT_AutoFilter`, 18.3.1.2) covers the header and data rows. `x:tableColumns`
// (`CT_TableColumns`, 18.5.1.4) has `@count` and one `x:tableColumn` (`CT_TableColumn`, 18.5.1.3)
// for each column, with an `@id` unique in the table and a `@name`, which "shall be displayed in
// the header row". The names are `ST_Xstring` values, so `encodeXstring` escapes them.
// `x:tableStyleInfo` (`CT_TableStyleInfo`, 18.5.1.5) names `TableStyleMedium2`, a predefined
// table style of Annex G.
//
// An edit keeps every child that it does not name in place, also an element of another
// namespace and text (`list-children.ts`). The filter of the table holds `x:filterColumn` and
// `x:sortState` children (`CT_AutoFilter`, 18.3.1.2), whose `@colId` and `@ref` depend on the
// table range. The checks read the plain ones; a child inside Markup Compatibility content
// (ECMA-376 Part 3, 7.3 and 7.5) is one that a reader can take and the checks do not see, so an
// edit of the range or the columns refuses a filter with such a child.

import { escapeXmlAttribute } from '@eigenpal/ooxml-core';
import { columnLetters } from '../cell-ref.ts';
import { NS } from '../package/namespaces.ts';
import { attr, child, children } from '../package/query.ts';
import type { Element, XmlPart } from '../package/tree.ts';
import { IdSource, plainAttr, smlElement, withAttr } from '../store/tree-edit.ts';
import { encodeXstring } from '../workbook/xstring.ts';
import { editedItems, itemCount, listAmbiguity } from './list-children.ts';
import type { TableRange } from '../workbook/table-index.ts';
import { readUnsigned } from '../workbook/table-definition.ts';

/** The A1 text of a zero-based range. */
export const rangeRef = ([top, left, bottom, right]: TableRange): string =>
  `${columnLetters(left + 1)}${top + 1}:${columnLetters(right + 1)}${bottom + 1}`;

const value = (s: string) => escapeXmlAttribute(encodeXstring(s));

/** The text of a new table part: a header row, the filter, the columns and the style. */
export function newTableXml(
  id: number,
  name: string,
  range: TableRange,
  names: readonly string[]
): string {
  const ref = rangeRef(range);
  const columns = names.map((n, i) => `<tableColumn id="${i + 1}" name="${value(n)}"/>`).join('');
  return (
    `<table xmlns="${NS.x}" id="${id}" name="${value(name)}" displayName="${value(name)}" ref="${ref}">` +
    `<autoFilter ref="${ref}"/><tableColumns count="${names.length}">${columns}</tableColumns>` +
    '<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" ' +
    'showRowStripes="1" showColumnStripes="0"/></table>'
  );
}

/** The largest `xsd:unsignedInt`, the type of `x:table/@id` and `x:tableColumn/@id`. */
export const MAX_ID = 0xffffffff;

/**
 * `n` ids that no id of `used` has: one more than the largest, while that stays an
 * `xsd:unsignedInt`, then the smallest free ids from 1. The search is bounded by the ids in use.
 */
export function freeIds(used: ReadonlySet<number>, n: number): number[] {
  const out: number[] = [];
  let next = 0;
  for (const id of used) next = Math.max(next, id);
  while (out.length < n && next < MAX_ID) out.push((next += 1));
  for (let id = 1; out.length < n && id <= used.size + n; id += 1)
    if (!used.has(id) && !out.includes(id)) out.push(id);
  return out;
}

/** What an edit of a table part changes. */
export interface TableEdit {
  /** The new `@ref`, and the new `x:autoFilter/@ref` (the range without the totals rows). */
  readonly range?: TableRange;
  readonly filterRange?: TableRange;
  /** The new `@name` and `@displayName`. */
  readonly name?: string;
  /** Keep the first `keep` columns, then add one column for each name, with new ids. */
  readonly columns?: { readonly keep: number; readonly add: readonly string[] };
  /** The new `@name` of the column at `index` among the `x:tableColumn` children. */
  readonly columnName?: { readonly index: number; readonly name: string };
}

/**
 * The table part with `edit` applied, or why it cannot be edited safely. Only the attributes and
 * the `x:tableColumn` elements that the edit names change: every other child of `x:table` and of
 * `x:tableColumns` stays in place (`list-children.ts`). A range edit of a table whose children,
 * or whose filter's children, include Markup Compatibility content is refused, as such content
 * can hold another filter, filter column, sort state or column list. A dropped column with a
 * child element (a formula, an XML mapping, an extension, or content of another namespace) is
 * refused: the edit would lose that content.
 */
export function editTable(part: XmlPart, edit: TableEdit): XmlPart | string {
  const ids = new IdSource(part);
  let root = part.root;
  if (edit.range || edit.filterRange || edit.columns) {
    const filter = child(root, 'x:autoFilter');
    const why = listAmbiguity(root) ?? (filter ? listAmbiguity(filter) : undefined);
    if (why) return why;
  }
  if (edit.range) root = withAttr(root, 'ref', rangeRef(edit.range));
  if (edit.name !== undefined) {
    root = withAttr(root, 'name', encodeXstring(edit.name));
    root = withAttr(root, 'displayName', encodeXstring(edit.name));
  }
  const kids = root.children.slice();
  const filter = child(root, 'x:autoFilter');
  if (edit.filterRange && filter)
    kids[kids.indexOf(filter)] = withAttr(filter, 'ref', rangeRef(edit.filterRange));
  if (edit.columns || edit.columnName) {
    const list = child(root, 'x:tableColumns');
    if (!list) return 'the table has no tableColumns element';
    const why = listAmbiguity(list);
    if (why) return why;
    const cols = children(list, 'x:tableColumn');
    const removed = new Set<Element>();
    const added: Element[] = [];
    const replaced = new Map<Element, Element>();
    if (edit.columns) {
      const { keep, add } = edit.columns;
      if (keep > cols.length) return 'the table has fewer columns than the edit keeps';
      for (const c of cols.slice(keep)) {
        if (c.children.some((n) => n.type === 'element'))
          return `the column ${attr(c, 'name') ?? ''} holds content that the edit would drop`;
        removed.add(c);
      }
      // A new `@id` is unique in the table (18.5.1.3), among the kept and the dropped columns.
      const used = new Set<number>();
      for (const c of cols) {
        const id = readUnsigned(attr(c, 'id'));
        if (typeof id === 'number') used.add(id);
      }
      const fresh = freeIds(used, add.length);
      if (fresh.length < add.length) return 'no column id is free';
      add.forEach((name, i) =>
        added.push(
          smlElement(ids, 'tableColumn', list.kind, [
            plainAttr('id', String(fresh[i])),
            plainAttr('name', encodeXstring(name)),
          ])
        )
      );
    }
    if (edit.columnName) {
      const at = cols[edit.columnName.index];
      if (!at || removed.has(at)) return 'the column to rename is not in the table';
      replaced.set(at, withAttr(at, 'name', encodeXstring(edit.columnName.name)));
    }
    const next = editedItems(list, 'tableColumn', removed, added, replaced);
    kids[kids.indexOf(list)] = {
      ...withAttr(list, 'count', String(itemCount(next, 'tableColumn'))),
      children: next,
    };
  }
  return { ...part, root: { ...root, children: kids }, nextId: ids.next };
}
