// The saved sort state of a table sort (change `workbook-table-editing`, task 2.2).
//
// `x:sortState` (`CT_SortState`, ECMA-376 Part 1, 18.3.1.92) "preserves the AutoFilter sort
// state": `@ref` is the whole range of data to sort, and `@caseSensitive` the one case policy of
// the sort. Each `x:sortCondition` (`CT_SortCondition`, 18.3.1.91) holds one key in order: `@ref`
// is the column of the key inside that range, and `@descending` its direction. The sort writes a
// sort by value (`@sortBy`, `ST_SortBy`, 18.18.72, default `value`), so it writes no `@sortBy`,
// `@customList`, `@dxfId` or icon.
//
// Where: inside the `x:autoFilter` of the table (`CT_AutoFilter`, 18.3.1.2: `x:filterColumn`*,
// `x:sortState`?, `x:extLst`?) when the table has one, else as the child of `x:table` after
// `x:autoFilter` and before `x:tableColumns` (`CT_Table`, 18.5.1.2). A sort replaces the sort
// state that the table had, in either place. It refuses a sort state that holds anything it
// would drop: a child other than `x:sortCondition`, or an attribute in a namespace, and a sort by
// columns (`@columnSort`, which does not apply to a table filter), which is another kind of sort.

import { NS } from '../package/namespaces.ts';
import { listAmbiguity } from './list-children.ts';
import { attr, child, children as elements } from '../package/query.ts';
import type { Element, Node, XmlPart } from '../package/tree.ts';
import { IdSource, plainAttr, smlElement } from '../store/tree-edit.ts';

/** The sort state that a sort saves. Refs are A1 ranges of the sheet. */
export interface SortStateSpec {
  readonly ref: string;
  readonly caseSensitive: boolean;
  readonly conditions: readonly { readonly ref: string; readonly descending: boolean }[];
}

const isTrue = (v: string | undefined) => v?.trim() === '1' || v?.trim() === 'true';

/** Why the sort state `el` cannot be replaced, or undefined. */
// The replacement owns only the attributes of CT_SortState and
// CT_SortCondition (18.3.1.92, 18.3.1.91). Check each child before
// replacing its parent, including on an otherwise unchanged sort.
function keptContent(el: Element): string | undefined {
  const state = new Set(['columnSort', 'caseSensitive', 'sortMethod', 'ref']);
  const condition = new Set([
    'descending',
    'sortBy',
    'ref',
    'customList',
    'dxfId',
    'iconSet',
    'iconId',
  ]);
  const extra = (e: Element, names: ReadonlySet<string>) =>
    e.attrs.some((a) => a.ns !== '' || !names.has(a.local));
  const drop = 'the sort state of the table holds content that a new sort state would drop';
  if (extra(el, state)) return drop;
  if (isTrue(attr(el, 'columnSort')?.trim()))
    return 'the sort state of the table sorts by columns, which a table sort does not replace';
  for (const n of el.children) {
    if (n.type === 'text') {
      if (n.value.trim()) return drop;
      continue;
    }
    if (
      n.ns !== NS.x ||
      n.local !== 'sortCondition' ||
      extra(n, condition) ||
      n.children.some((c) => c.type !== 'text' || c.value.trim() !== '')
    )
      return drop;
  }
  return undefined;
}

/** Whether `el` holds exactly `spec`, with no other attribute. */
function same(el: Element | undefined, spec: SortStateSpec): boolean {
  if (
    !el ||
    attr(el, 'ref') !== spec.ref ||
    isTrue(attr(el, 'caseSensitive')) !== spec.caseSensitive
  )
    return false;
  if (el.attrs.some((a) => a.local !== 'ref' && a.local !== 'caseSensitive')) return false;
  const conditions = el.children.filter((n): n is Element => n.type === 'element');
  return (
    conditions.length === spec.conditions.length &&
    conditions.every(
      (c, i) =>
        attr(c, 'ref') === spec.conditions[i]!.ref &&
        isTrue(attr(c, 'descending')) === spec.conditions[i]!.descending &&
        c.attrs.every((a) => a.local === 'ref' || a.local === 'descending')
    )
  );
}

/**
 * The table part with `spec` as its sort state; `undefined` when the part holds it already; or
 * why the sort state that the table has cannot be replaced.
 */
export function withSortState(tree: XmlPart, spec: SortStateSpec): XmlPart | undefined | string {
  const root = tree.root;
  const filter = child(root, 'x:autoFilter');
  // The table and its filter can each own one direct sort state
  // (CT_Table, 18.5.1.2 and CT_AutoFilter, 18.3.1.2). Do not leave
  // a second effective state in an alternate branch.
  const ambiguity = listAmbiguity(root) ?? (filter ? listAmbiguity(filter) : undefined);
  if (ambiguity) return ambiguity;
  if (
    elements(root, 'x:sortState').length > 1 ||
    elements(filter, 'x:sortState').length > 1 ||
    elements(root, 'x:autoFilter').length > 1
  )
    return 'the table has more than one filter or sort state for the same owner';
  const inTable = child(root, 'x:sortState');
  const inFilter = filter ? child(filter, 'x:sortState') : undefined;
  for (const el of [inTable, inFilter]) {
    const why = el ? keptContent(el) : undefined;
    if (why) return why;
  }
  if (filter ? same(inFilter, spec) && !inTable : same(inTable, spec)) return undefined;

  const ids = new IdSource(tree);
  const parentKind = filter ? filter.kind : root.kind;
  const state = smlElement(
    ids,
    'sortState',
    parentKind,
    [plainAttr('ref', spec.ref), ...(spec.caseSensitive ? [plainAttr('caseSensitive', '1')] : [])],
    []
  );
  const conditions = spec.conditions.map((c) =>
    smlElement(ids, 'sortCondition', state.kind, [
      ...(c.descending ? [plainAttr('descending', '1')] : []),
      plainAttr('ref', c.ref),
    ])
  );
  const sortState: Element = { ...state, children: conditions };

  // The children of the root without the old sort state of the table.
  let children: Node[] = root.children.filter((n) => n !== inTable);
  if (filter) {
    const kept = filter.children.filter((n) => n !== inFilter);
    const at = kept.findIndex((n) => n.type === 'element' && n.ns === NS.x && n.local === 'extLst');
    kept.splice(at < 0 ? kept.length : at, 0, sortState);
    children = children.map((n) => (n === filter ? { ...filter, children: kept } : n));
  } else {
    const at = children.findIndex(
      (n) => n.type === 'element' && n.ns === NS.x && n.local === 'tableColumns'
    );
    children.splice(at < 0 ? children.length : at, 0, sortState);
  }
  return { ...tree, root: { ...root, children }, nextId: ids.next };
}
