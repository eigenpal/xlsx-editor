// The item list of a shared string table part, for `sharedStringItems` (`workbook-index.ts`).
//
// `x:sst` (`CT_Sst`, ECMA-376 Part 1, 18.4.9) holds `x:si` items (18.4.8) and then an optional
// `x:extLst`. When every child of the root is an `x:si`, the child list of the root is the item
// list, and no copy is made. Otherwise the list is a new array of the `x:si` children. An append
// to the table (`store/shared-strings.ts`) makes a new child list, and gives the item list of
// the new part revision here, so a read after an edit scans no child: the child list itself when
// it holds only `x:si` items, else a new array that the append filled in its one pass.

import { NS } from '../package/namespaces.ts';
import type { Element, XmlPart } from '../package/tree.ts';

// Defined as `true` in the package build, so each work probe below is dead code there
// (`work-probe.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

const lists = new WeakMap<XmlPart, readonly Element[]>();
/**
 * The list that each list from an append extends: the same items at the same indexes, then the
 * new items. A weak reference: the record keeps no earlier list alive, and covers one append.
 */
const extended = new WeakMap<readonly Element[], WeakRef<readonly Element[]>>();

// Work counters for tests, as `sheetIndexTestRecorder` (`sheet-index.ts`). A shipped build
// removes each increment.
let builds = 0;
let visits = 0;
let copies = 0;
let given = 0;
let givenCopies = 0;
let givenItems = 0;

/**
 * @internal The builds of an item list (a miss of the cache), the children that they read, the
 * builds that made a new array, the lists that an append gave, and of those the lists that are
 * a new array (`givenCopies`) with the items that they hold (`givenItems`). Not on any entry.
 */
export function sharedStringListTestRecorder(): {
  readonly builds: number;
  readonly visits: number;
  readonly copies: number;
  readonly given: number;
  readonly givenCopies: number;
  readonly givenItems: number;
  reset(): void;
} {
  return {
    get builds() {
      return builds;
    },
    get visits() {
      return visits;
    },
    get copies() {
      return copies;
    },
    get given() {
      return given;
    },
    get givenCopies() {
      return givenCopies;
    },
    get givenItems() {
      return givenItems;
    },
    reset() {
      builds = 0;
      visits = 0;
      copies = 0;
      given = 0;
      givenCopies = 0;
      givenItems = 0;
    },
  };
}

/** Whether a child of `x:sst` is an `x:si`: the test of `children(root, 'x:si')` (`query.ts`). */
export function isStringItem(node: XmlPart['root']['children'][number]): node is Element {
  return node.type === 'element' && node.ns === NS.x && node.local === 'si';
}

/** The `x:si` children of the root of `part`, in order. The same array for the same part. */
export function stringItemList(part: XmlPart): readonly Element[] {
  const hit = lists.get(part);
  if (hit) return hit;
  if (typeof __XLSX_SHIPPING__ === 'undefined') builds += 1;
  const kids = part.root.children;
  // One pass: the leading `x:si` children, then, after the first other child, a new array.
  let k = 0;
  while (k < kids.length && isStringItem(kids[k]!)) k += 1;
  let items: readonly Element[];
  if (k === kids.length) items = kids as readonly Element[];
  else {
    const out = kids.slice(0, k) as Element[];
    for (let i = k + 1; i < kids.length; i += 1) {
      const node = kids[i]!;
      if (isStringItem(node)) out.push(node);
    }
    items = out;
    if (typeof __XLSX_SHIPPING__ === 'undefined') copies += 1;
  }
  if (typeof __XLSX_SHIPPING__ === 'undefined') visits += kids.length;
  lists.set(part, items);
  return items;
}

/**
 * Gives the item list of a new revision of the table, made by an append. `items` must be the
 * child list of the root of `part`, and each child an `x:si`: the caller knows this from the
 * revision that it appended to. A part that has a list already keeps it.
 */
export function giveStringItemList(
  part: XmlPart,
  items: readonly Element[],
  from?: readonly Element[]
): void {
  if (lists.has(part)) return;
  if (items !== part.root.children) throw new Error('a given item list is the child list');
  lists.set(part, items);
  recordExtension(items, from);
  if (typeof __XLSX_SHIPPING__ === 'undefined') given += 1;
}

/**
 * Gives the item list of a new revision of the table, made by an append, when a child of the
 * root is not an `x:si`: `items` is a new array of the `x:si` children of `part`, in order, that
 * the append filled while it copied the child list. A part that has a list already keeps it.
 */
export function giveFilteredStringItemList(
  part: XmlPart,
  items: readonly Element[],
  from?: readonly Element[]
): void {
  if (lists.has(part)) return;
  if (items === part.root.children) throw new Error('a filtered item list is a new array');
  lists.set(part, items);
  recordExtension(items, from);
  if (typeof __XLSX_SHIPPING__ === 'undefined') {
    given += 1;
    givenCopies += 1;
    givenItems += items.length;
  }
}

/**
 * Records that `items` extends `from`: an append keeps every item of the previous revision at its
 * index and adds the new items after the last one (`CT_Sst`, ECMA-376 Part 1, 18.4.9; the order
 * proof of `shared-string-order.ts`). The caller gives `from` only when it appended to that list.
 * A list that is not longer, or whose first and last earlier items moved, records nothing.
 */
function recordExtension(items: readonly Element[], from: readonly Element[] | undefined): void {
  if (!from || items.length <= from.length) return;
  if (from.length > 0 && (items[0] !== from[0] || items[from.length - 1] !== from.at(-1))) return;
  extended.set(items, new WeakRef(from));
}

/**
 * The item list of `part` when a read or an append already made it, else undefined. It reads
 * no child.
 */
export function builtStringItemList(part: XmlPart): readonly Element[] | undefined {
  return lists.get(part);
}

/**
 * Whether `next` holds every item of `previous` at the same index: the same list, or the list of
 * an append to `previous`. A reader that read only items below `previous.length` reads the same
 * items from `next`. False when the append is not recorded or `previous` was released.
 */
export function itemListExtends(next: readonly Element[], previous: readonly Element[]): boolean {
  return next === previous || extended.get(next)?.deref() === previous;
}
