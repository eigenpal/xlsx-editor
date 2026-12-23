// The `x:autoFilter` element of a filter and the edits of its criteria (change
// `workbook-table-editing`, task 2.3). The element is a child of a table part or of a worksheet,
// so one reader and one writer serve both: `filter.ts` edits the filter of a table, and
// `worksheet-filter.ts` the filter of a worksheet.
//
// ECMA-376 Part 1: `x:autoFilter` (`CT_AutoFilter`, 18.3.1.2) holds `x:filterColumn`*
// (`CT_FilterColumn`, 18.3.2.7), `x:sortState`? (`CT_SortState`, 18.3.1.92) and `x:extLst`?. An
// edit writes or removes one criterion, `x:filters` (`CT_Filters`, 18.3.2.8) of `x:filter`
// (`CT_Filter`, 18.3.2.6), and keeps every other child and attribute.

import { NS } from '../package/namespaces.ts';
import { attr, child, children } from '../package/query.ts';
import type { Element, Node, XmlPart } from '../package/tree.ts';
import { MAX_CELL_TEXT, type OpRejection } from '../store/ops.ts';
import { IdSource, plainAttr, smlElement } from '../store/tree-edit.ts';
import { readUnsigned } from '../workbook/table-definition.ts';
import { encodeXstring } from '../workbook/xstring.ts';
import {
  MAX_FILTER_VALUES,
  clearableCriterion,
  columnCriterion,
  foldText,
  type ColumnCriterion,
} from './filter-criteria.ts';
import { ambiguousFilter } from './filter-scope.ts';
import { listAmbiguity } from './list-children.ts';

/** The most text units that one filter op reads. */
export const MAX_FILTER_UNITS = 8_000_000;

const no = (code: OpRejection['code'], subject: string, detail: string): OpRejection => ({
  code,
  subject,
  detail,
});

/** The `x:autoFilter` of a table part or of a worksheet, and its filter columns by `@colId`. */
export interface FilterElement {
  readonly el: Element;
  readonly columns: ReadonlyMap<number, Element>;
}

/** The filter element of `tree`, the part that holds it, or why its columns are not certain. */
export function filterElementOf(
  tree: XmlPart,
  owner: 'table' | 'worksheet' = 'table'
): FilterElement | string {
  const el = child(tree.root, 'x:autoFilter');
  if (!el) return `the ${owner} has no autoFilter element`;
  if (ambiguousFilter(tree.root)) return `the ${owner} has an ambiguous filter`;
  const why = listAmbiguity(el);
  if (why) return why;
  const columns = new Map<number, Element>();
  for (const fc of children(el, 'x:filterColumn')) {
    const colId = readUnsigned(attr(fc, 'colId'));
    if (typeof colId !== 'number' || columns.has(colId))
      return 'a filter column has no colId, or one that another filter column has';
    columns.set(colId, fc);
  }
  return { el, columns };
}

export const criteriaOf = (f: FilterElement): Map<number, ColumnCriterion> =>
  new Map([...f.columns].map(([colId, fc]) => [colId, columnCriterion(fc)]));

export const hasCriteria = (criteria: ReadonlyMap<number, ColumnCriterion>) =>
  [...criteria.values()].some((c) => c.kind !== 'none');

/** The values of a set op, deduplicated without regard to case, or why they do not read. */
export function valuesOf(name: string, values: unknown, blank: unknown): string[] | OpRejection {
  if (blank !== undefined && typeof blank !== 'boolean')
    return no('bad-value', name, '`blank` is a boolean');
  if (!Array.isArray(values) || values.length > MAX_FILTER_VALUES)
    return no('bad-value', name, `the values are a list of at most ${MAX_FILTER_VALUES} texts`);
  const out: string[] = [];
  const seen = new Set<string>();
  let units = MAX_FILTER_UNITS;
  for (const v of values as readonly unknown[]) {
    if (typeof v !== 'string') return no('bad-value', name, 'each value is a text');
    if (v === '') return no('bad-value', name, 'an empty value is the `blank` flag');
    if (v.length > MAX_CELL_TEXT)
      return no('text-too-long', name, `a value is longer than ${MAX_CELL_TEXT} characters`);
    if ((units -= v.length) < 0)
      return no('range-too-large', name, 'the filter list holds too much text');
    const folded = foldText(v);
    if (seen.has(folded)) continue;
    seen.add(folded);
    out.push(v);
  }
  return out;
}

/** The attributes of a filter column other than `@colId`: its button flags and any other. */
const keepsAttributes = (fc: Element) => fc.attrs.some((a) => a.ns !== '' || a.local !== 'colId');

/** Why replacing or clearing the criterion of `fc` would drop content. */
function droppedContent(fc: Element): string | undefined {
  return clearableCriterion(fc)
    ? undefined
    : 'the filter column holds content that the op would drop';
}

/** The part with `x:filterColumn` `colId` holding `values` and `blank`. */
export function withValues(
  tree: XmlPart,
  f: FilterElement,
  colId: number,
  values: readonly string[],
  blank: boolean
): XmlPart | string {
  const ids = new IdSource(tree);
  const old = f.columns.get(colId);
  if (old) {
    const why = droppedContent(old);
    if (why) return why;
  }
  const column =
    old ?? smlElement(ids, 'filterColumn', f.el.kind, [plainAttr('colId', `${colId}`)]);
  const filters = smlElement(ids, 'filters', column.kind, blank ? [plainAttr('blank', '1')] : []);
  const items = values.map((v) =>
    smlElement(ids, 'filter', filters.kind, [plainAttr('val', encodeXstring(v))])
  );
  const next: Element = { ...column, children: [{ ...filters, children: items }] };
  const kids: Node[] = f.el.children.slice();
  if (old) kids[kids.indexOf(old)] = next;
  else {
    // `CT_AutoFilter` is a sequence: `x:filterColumn`*, `x:sortState`?, `x:extLst`?. The new
    // column goes in `@colId` order among the filter columns, before the sort state.
    const at = kids.findIndex(
      (n) =>
        n.type === 'element' &&
        n.ns === NS.x &&
        (n.local === 'sortState' ||
          n.local === 'extLst' ||
          (n.local === 'filterColumn' && (readUnsigned(attr(n, 'colId')) ?? 0) > colId))
    );
    kids.splice(at < 0 ? kids.length : at, 0, next);
  }
  return withFilter(tree, f, kids, ids);
}

/** The part without the criteria of the columns `colIds`. */
export function withoutCriteria(
  tree: XmlPart,
  f: FilterElement,
  colIds: readonly number[]
): XmlPart | string | undefined {
  const ids = new IdSource(tree);
  const replaced = new Map<Element, Element | null>();
  for (const colId of colIds) {
    const fc = f.columns.get(colId);
    if (!fc || !fc.children.some((n) => n.type === 'element')) continue;
    const why = droppedContent(fc);
    if (why) return why;
    // A column that keeps button flags stays, with no criterion (18.3.2.7).
    replaced.set(fc, keepsAttributes(fc) ? { ...fc, children: [] } : null);
  }
  if (replaced.size === 0) return undefined;
  const kids: Node[] = [];
  for (const n of f.el.children) {
    const r = n.type === 'element' ? replaced.get(n) : undefined;
    if (r === undefined) kids.push(n);
    else if (r) kids.push(r);
  }
  return withFilter(tree, f, kids, ids);
}

function withFilter(tree: XmlPart, f: FilterElement, kids: Node[], ids: IdSource): XmlPart {
  const root = tree.root;
  const children = root.children.map((n) => (n === f.el ? { ...f.el, children: kids } : n));
  return { ...tree, root: { ...root, children }, nextId: ids.next };
}
