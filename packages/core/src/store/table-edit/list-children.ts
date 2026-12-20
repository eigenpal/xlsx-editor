// The children of a list element that a table op edits: `x:tableParts` (`CT_TableParts`, ECMA-376
// Part 1, 18.3.1.95) of a worksheet, and `x:tableColumns` (`CT_TableColumns`, 18.5.1.4) of a
// table part (change `workbook-table-editing`, task 2.1). An op changes only the items that it
// names. Every other child stays in place: text, an element in another namespace, and its
// namespace declarations and attributes.
//
// Markup Compatibility (ECMA-376 Part 3) can make the items of a list depend on the consumer:
// `mc:AlternateContent` (7.5) selects one `mc:Choice` (7.6) or the `mc:Fallback` (7.7), and an
// element of an ignorable namespace (7.2) with `mc:ProcessContent` (7.3) gives its content to its
// parent. A list with such a child has no single set of items, so an op refuses to edit it, and
// a worksheet whose `x:tableParts` is inside `mc:AlternateContent` is refused too.

import { NS } from '../package/namespaces.ts';
import type { Element, Node } from '../package/tree.ts';

/** The deepest level below a child that the search for a SpreadsheetML element reads. */
const MAX_DEPTH = 4;

const isElement = (n: Node): n is Element => n.type === 'element';

/** Whether `el` holds a SpreadsheetML element named `local` (any name when undefined). */
function holds(el: Element, local: string | undefined, depth = 0): boolean {
  if (depth > MAX_DEPTH) return true;
  for (const c of el.children) {
    if (!isElement(c)) continue;
    if (c.ns === NS.x) {
      // A child of a SpreadsheetML element cannot become its sibling.
      if (local === undefined || c.local === local) return true;
    } else if (holds(c, local, depth + 1)) return true;
  }
  return false;
}

/**
 * Why the children of `list` are not one plain list of `x:<item>` elements: a Markup
 * Compatibility element among them, or an element of another namespace that holds a
 * SpreadsheetML element (content that `mc:ProcessContent` can give to the list). An element of
 * another namespace with no SpreadsheetML content stays in place.
 */
export function listAmbiguity(list: Element): string | undefined {
  for (const c of list.children) {
    if (!isElement(c) || c.ns === NS.x) continue;
    if (c.ns === NS.mc) return `the ${list.local} element holds markup compatibility content`;
    if (holds(c, undefined))
      return `the ${list.local} element holds SpreadsheetML content inside ${c.local}`;
  }
  return undefined;
}

/** Whether a child of a worksheet holds `x:tableParts`, kept with the immutable child element. */
const wrapsList = new WeakMap<Element, boolean>();

/** Whether `c`, a child of a worksheet in another namespace, holds `x:tableParts`. */
export function holdsTableList(c: Element): boolean {
  if (c.ns === NS.x) return false;
  let wraps = wrapsList.get(c);
  if (wraps === undefined) wrapsList.set(c, (wraps = holds(c, 'tableParts')));
  return wraps;
}

/**
 * Why the worksheet `root` has no single `x:tableParts` to edit: two of them, one inside
 * `mc:AlternateContent` or another wrapper, or one whose children are ambiguous.
 */
export function tablePartsAmbiguity(root: Element): string | undefined {
  let lists = 0;
  for (const c of root.children) {
    if (!isElement(c)) continue;
    if (c.ns === NS.x && c.local === 'tableParts') {
      lists += 1;
      const why = listAmbiguity(c);
      if (why) return why;
    } else if (holdsTableList(c)) return `the worksheet has a tableParts element inside ${c.local}`;
  }
  return lists > 1 ? 'the worksheet has more than one tableParts element' : undefined;
}

/** The answer of {@link sheetListAmbiguity}, kept with the immutable workbook root. */
const sheetLists = new WeakMap<Element, string | null>();

/**
 * Why the workbook `root` (`x:workbook`, `CT_Workbook`, ECMA-376 Part 1, 18.2.27) has no single
 * plain list of sheets (`x:sheets`, `CT_Sheets`, 18.2.20, of `x:sheet`, 18.2.19): two lists, a
 * list inside `mc:AlternateContent` or another wrapper of the root, or a list with such content
 * among its items ({@link listAmbiguity}). The workbook index reads only the plain items, so a
 * table op would miss the tables and the formulas of a sheet that only a reader that unwraps
 * the content sees (Part 3, 9.2 and 9.3). Content of another namespace with no SpreadsheetML
 * element in it stays, as for a table list. Read once for each root.
 */
export function sheetListAmbiguity(root: Element): string | undefined {
  const kept = sheetLists.get(root);
  if (kept !== undefined) return kept ?? undefined;
  let lists = 0;
  let why: string | undefined;
  for (const c of root.children) {
    if (!isElement(c)) continue;
    if (c.ns === NS.x && c.local === 'sheets') {
      lists += 1;
      why = listAmbiguity(c);
    } else if (c.ns !== NS.x && holds(c, 'sheets'))
      why = `the workbook has a sheets element inside ${c.local}`;
    if (why) break;
  }
  if (!why && lists > 1) why = 'the workbook has more than one sheets element';
  sheetLists.set(root, why ?? null);
  return why;
}

/**
 * Determine which side of a new table list a worksheet child needs. Stop each
 * path at the first SpreadsheetML element. An extension list of x:sheetViews
 * (CT_SheetViews, ECMA-376 Part 1, 18.3.1.88) belongs to that collection.
 * Alternate branches can expose different worksheet children (Part 3, 9.2, 9.3).
 */
function positions(child: Element, depth = 0): number {
  if (child.ns === NS.x) return child.local === 'extLst' ? AFTER : BEFORE;
  if (depth > MAX_DEPTH) return BEFORE | AFTER;
  let found = 0;
  for (const n of child.children) {
    if (isElement(n)) found |= positions(n, depth + 1);
    if (found === (BEFORE | AFTER)) break;
  }
  return found;
}

const BEFORE = 1;
const AFTER = 2;

/**
 * CT_Worksheet (18.3.1.99) puts only x:extLst after x:tableParts. No one
 * insertion point works if a wrapper can also supply an earlier child such
 * as x:ignoredErrors (CT_IgnoredErrors, 18.3.1.51). Keep that wrapper intact.
 */
export function newTablePartsAt(root: Element): number | undefined {
  let at = root.children.length;
  for (let i = 0; i < root.children.length; i++) {
    const n = root.children[i]!;
    if (!isElement(n)) continue;
    const side = positions(n);
    if (side & AFTER) at = Math.min(i, at);
    if (side & BEFORE && at <= i) return undefined;
  }
  return at;
}

/**
 * The children of `list` with the `x:<item>` elements in `removed` taken out and `added`
 * placed after the last item (first when there is none). Every other child stays in place.
 */
export function editedItems(
  list: Element,
  item: string,
  removed: ReadonlySet<Element>,
  added: readonly Element[],
  replaced: ReadonlyMap<Element, Element> = new Map()
): Node[] {
  const isItem = (c: Node) => isElement(c) && c.ns === NS.x && c.local === item;
  let last = -1;
  list.children.forEach((c, i) => {
    if (isItem(c)) last = i;
  });
  const out: Node[] = [];
  const addAll = () => {
    for (const a of added) out.push(a);
  };
  if (last < 0) addAll();
  list.children.forEach((c, i) => {
    if (!isElement(c) || !removed.has(c)) out.push(isElement(c) ? (replaced.get(c) ?? c) : c);
    if (i === last) addAll();
  });
  return out;
}

/** The `x:<item>` children among `nodes`. */
export const itemCount = (nodes: readonly Node[], item: string): number =>
  nodes.filter((c) => isElement(c) && c.ns === NS.x && c.local === item).length;
