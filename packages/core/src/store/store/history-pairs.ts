// The pairs of old and new children that the history charge compares (change
// `workbook-action-performance`, task 4.3; `history-charge.ts`). An edit copies the path to what
// it changes, so an old child that the new child list does not hold is compared with its copy
// among the new children: the one that keeps its content (`copyOf`, `innerCopies`), else the next
// new child of its name in order. A short list of members is scanned in a copy, and the
// `keysOf` keys of a few new children (three or fewer each) are scanned, not mapped. The keys of
// every child or grandchild are always mapped, and a name queue is found by map reads. The
// answers and the counted reads are the same, and each item of a tree list is read once for each
// slot that the work probe counts.
//
// The content, by ECMA-376 Part 1: `x:row` (`CT_Row`, 18.3.1.73), `x:c` (`CT_Cell`, 18.3.1.4)
// and its value `x:v` (18.3.1.96).

import type { Element } from '../package/tree.ts';
// Defined as `true` in the package build, so each work probe below is dead code there
// (`work-probe.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/** The list slots that the pairs read, for the work probe of the charge (`takePairSlots`). */
let pairSlots = 0;

/** The slots that the pairs read since the last call, which the charge adds to its own. */
export function takePairSlots(): number {
  const n = pairSlots;
  pairSlots = 0;
  return n;
}

/**
 * The members of a list that a walk compared with: a set, or for a short list a copy, which a
 * scan reads faster than a new set. Both read each item of the list once, so a scan reads no
 * item of the tree again. The work probe counts the same slots for both.
 */
export type Members = ReadonlySet<object> | readonly object[];

/** The longest list that `keptOf` and `membersOf` scan instead of making a set. */
export const SHORT = 8;

/** Whether `members` holds `o`. */
export const holds = (members: Members, o: object): boolean =>
  members instanceof Set ? members.has(o) : (members as readonly object[]).includes(o);

/** The members of `items`, made with no work count: a copy of a short list, else a set. */
export const membersOf = (items: readonly object[]): Members =>
  items.length <= SHORT ? items.slice() : new Set(items);

const nameOf = (el: Element): string => `${el.ns} ${el.local}`;

/** Whether two elements have one name. */
export const sameName = (a: Element, b: Element): boolean => a.ns === b.ns && a.local === b.local;

/** The new children of one name, in order, and the next one that the pairs in order read. */
interface Queue {
  readonly ns: string;
  readonly items: Element[];
  at: number;
  /**
   * On the first queue of a local name: the queues of the other namespaces with that local name,
   * by namespace. One map read finds each, however many namespaces share the local name.
   */
  others?: Map<string, Queue>;
}

/** The queue of the name of `el`: by its local name, then its namespace, with no new string. */
export function queueOf(fresh: Fresh, el: Element): Queue | undefined {
  const first = fresh.named.get(el.local);
  return !first || first.ns === el.ns ? first : first.others?.get(el.ns);
}

/**
 * The keys of the content that a copy keeps from the element that it copies: its child list,
 * its first child, and the child list of that child. An edit copies the path to what it
 * changes, so a copy keeps its child list, its first child, or a copy of its first child that
 * keeps the child list below it. An empty list is no key: two elements can share one.
 */
export function keysOf(el: Element): readonly object[] {
  const first = el.children[0];
  if (!first) return [];
  if (typeof __XLSX_SHIPPING__ === 'undefined') pairSlots += 1;
  return first.type === 'element' && first.children.length > 0
    ? [el.children, first, first.children]
    : [el.children, first];
}

/**
 * The keys of every child of an element: each child, and the child list of each child that has
 * children. A copy whose first child changed, such as a renumbered row whose first cell is
 * empty, keeps an interior child or the child list of a copied child.
 */
function innerKeysOf(el: Element): readonly object[] {
  if (typeof __XLSX_SHIPPING__ === 'undefined') pairSlots += el.children.length;
  const keys: object[] = [];
  for (const k of el.children) {
    keys.push(k);
    if (k.type === 'element' && k.children.length > 0) keys.push(k.children);
  }
  return keys;
}

/**
 * The keys of the grandchildren of an element: each child of each child element, and its child
 * list. A copy of a row whose cells all changed their child lists, such as formulas that a row
 * delete rewrites, keeps the stored value of a cell (`x:v`, beside `x:f` in `x:c`: CT_Cell,
 * ECMA-376 Part 1, 18.3.1.4; 18.3.1.96) or its inline text (`x:is`).
 */
function deepKeysOf(el: Element): readonly object[] {
  if (typeof __XLSX_SHIPPING__ === 'undefined') pairSlots += el.children.length;
  const keys: object[] = [];
  for (const k of el.children) {
    if (k.type !== 'element') continue;
    if (typeof __XLSX_SHIPPING__ === 'undefined') pairSlots += k.children.length;
    for (const g of k.children) {
      keys.push(g);
      if (g.type === 'element' && g.children.length > 0) keys.push(g.children);
    }
  }
  return keys;
}

/**
 * The new children of an element that the old one did not hold: by the content that each keeps
 * (`keysOf`, then `innerKeysOf`, then `deepKeysOf`), and by name, in order. A key that two new
 * children hold maps to `null`: it names no copy.
 */
export interface Fresh {
  readonly held: Keyed;
  /** By the keys of every child of each, made when an old child has no other key. */
  inner?: Map<object, Element | null>;
  /** By the keys of every grandchild of each, made when an old child has no other key. */
  deep?: Map<object, Element | null>;
  /** The queues of each name, by local name (`queueOf`). */
  readonly named: Map<string, Queue>;
}

/**
 * The elements that hold each key: the one element, or `null` when two hold it. For a few
 * elements, their `keysOf` keys in order, which a scan reads faster than a new map; the answer
 * is the same. `keysOf` gives at most three keys, so a scan reads at most `3 * SHORT` keys. The
 * keys of every child or grandchild (`innerKeysOf`, `deepKeysOf`) can be many, so they are
 * always mapped (`keyMap`).
 */
type Keyed =
  | Map<object, Element | null>
  | { readonly els: readonly Element[]; readonly keys: readonly (readonly object[])[] };

/** The `keysOf` keys of each of `els`, read once each (`Keyed`). */
function heldOf(els: readonly Element[]): Keyed {
  return els.length <= SHORT ? { els, keys: els.map(keysOf) } : mapped(els, keysOf);
}

/** The map of the keys of each of `els`, by `keys`, read once each. */
function mapped(
  els: readonly Element[],
  keys: (el: Element) => readonly object[]
): Map<object, Element | null> {
  const map = new Map<object, Element | null>();
  for (const x of els)
    for (const k of keys(x)) {
      const other = map.get(k);
      if (other === undefined) map.set(k, x);
      else if (other !== x) map.set(k, null);
    }
  return map;
}

/** The one element of `index` that holds `k`, `null` when two hold it, else undefined. */
function holderOf(index: Keyed, k: object): Element | null | undefined {
  if (index instanceof Map) return index.get(k);
  let holder: Element | undefined;
  for (let i = 0; i < index.els.length; i += 1)
    if (index.keys[i]!.includes(k)) {
      if (holder) return null;
      holder = index.els[i];
    }
  return holder;
}

/**
 * The new children `els`: the elements of a new child list of `read` children that the old list
 * did not hold, which the caller collected in one pass over the list (`childrenWeight`).
 */
export function freshOf(els: readonly Element[], read: number): Fresh {
  if (typeof __XLSX_SHIPPING__ === 'undefined') pairSlots += read;
  const named = new Map<string, Queue>();
  for (const x of els) {
    const first = named.get(x.local);
    const queue = !first || first.ns === x.ns ? first : first.others?.get(x.ns);
    if (queue) queue.items.push(x);
    else if (!first) named.set(x.local, { ns: x.ns, items: [x], at: 0 });
    else (first.others ??= new Map()).set(x.ns, { ns: x.ns, items: [x], at: 0 });
  }
  return { held: heldOf(els), named };
}

/** The element that `index` gives for the first key of `keys`, with the name of `c`. */
function found(index: Keyed, keys: readonly object[], c: Element): Element | undefined {
  for (const k of keys) {
    const x = holderOf(index, k);
    if (x && x.ns === c.ns && x.local === c.local) return x;
  }
  return undefined;
}

/**
 * The copy of the old element `c` among the new children: the one new child that keeps its
 * child list, its first child or the child list of that child (`keysOf`). An edit that
 * renumbers rows or cells copies them, so a deleted or inserted sibling shifts the copies.
 */
export function copyOf(fresh: Fresh, c: Element): Element | undefined {
  return found(fresh.held, keysOf(c), c);
}

/**
 * The copies of the old children in `pending` that `copyOf` did not find, by any child or child
 * list that one new child keeps (`innerKeysOf`), such as an interior cell of a renumbered row
 * whose first and last cells are empty, and then, for a row, by any grandchild or its list
 * (`deepKeysOf`), such as the stored value of a formula cell whose formula changed. The keys are
 * read only for a name with two or more unpaired old children or new children: with one of
 * each, the pair in order is the same. The rest pair in order with a new child that no copy
 * claimed (`childrenWeight`); a pair never charges content that the new revision holds.
 */
export function innerCopies(
  fresh: Fresh,
  pending: readonly Element[],
  pairs: (Element | undefined)[]
) {
  let unpaired = 0;
  let last = -1;
  for (let i = 0; i < pending.length; i += 1)
    if (!pairs[i]) {
      unpaired += 1;
      last = i;
    }
  if (unpaired === 0) return;
  // The unclaimed new children of the name of `c`, by the pairs before any pair below.
  const claimed = membersOf(pairs as object[]);
  const newsOf = (c: Element): number => {
    let n = 0;
    for (const x of queueOf(fresh, c)?.items ?? []) if (!holds(claimed, x)) n += 1;
    return n;
  };
  // One unpaired old child: its name has one, so the keys are read only for two new children.
  if (unpaired === 1) {
    const c = pending[last]!;
    if (c.children.length > 0 && newsOf(c) >= 2) pairs[last] = innerCopy(fresh, c);
    return;
  }
  // The unpaired old children and the unclaimed new children of the name of each old child,
  // counted before any pair below: by a scan for a few, else by name.
  const open = pairs.map((pair) => !pair);
  const counts =
    pending.length <= SHORT
      ? undefined
      : (() => {
          const olds = new Map<string, number>();
          const news = new Map<string, number>();
          pending.forEach((c, i) => {
            if (!open[i]) return;
            const name = nameOf(c);
            olds.set(name, (olds.get(name) ?? 0) + 1);
            if (!news.has(name)) news.set(name, newsOf(c));
          });
          return { olds, news };
        })();
  // For a few, the counts of each name are read once, at its first unpaired old child: each
  // queue is read once, as with the counts by name.
  const olds: number[] = [];
  const news: number[] = [];
  if (!counts)
    for (let i = 0; i < pending.length; i += 1) {
      if (!open[i]) continue;
      const c = pending[i]!;
      let j = 0;
      while (j < i && !(open[j] && sameName(pending[j]!, c))) j += 1;
      if (j < i) {
        olds[i] = olds[j]!;
        news[i] = news[j]!;
        continue;
      }
      let n = 1;
      for (let k = i + 1; k < pending.length; k += 1)
        if (open[k] && sameName(pending[k]!, c)) n += 1;
      olds[i] = n;
      news[i] = newsOf(c);
    }
  for (let i = 0; i < pending.length; i += 1) {
    const c = pending[i]!;
    if (!open[i] || c.children.length === 0) continue;
    const name = counts ? nameOf(c) : '';
    const o = counts ? counts.olds.get(name)! : olds[i]!;
    const n = counts ? counts.news.get(name)! : news[i]!;
    if (o < 2 && n < 2) continue;
    pairs[i] = innerCopy(fresh, c);
  }
}

/** The map of the keys of each new child of `fresh`, by `keys`, in one pass over the queues. */
function keyMap(
  fresh: Fresh,
  keys: (el: Element) => readonly object[]
): Map<object, Element | null> {
  const els: Element[] = [];
  for (const first of fresh.named.values()) {
    for (const x of first.items) els.push(x);
    if (first.others)
      for (const queue of first.others.values()) for (const x of queue.items) els.push(x);
  }
  return mapped(els, keys);
}

/** The copy of `c` by the keys of its children, then for a row by those of its grandchildren. */
function innerCopy(fresh: Fresh, c: Element): Element | undefined {
  // With one child, the keys of the children are the keys of `keysOf`.
  if (c.children.length > 1) {
    fresh.inner ??= keyMap(fresh, innerKeysOf);
    const pair = found(fresh.inner, innerKeysOf(c), c);
    if (pair) return pair;
  }
  // A row (`x:row`, CT_Row, 18.3.1.73) copy can keep only the grandchildren: the values of its
  // cells. A cell keeps its value as a child, which `innerKeysOf` reads.
  if (c.kind !== 'row') return undefined;
  fresh.deep ??= keyMap(fresh, deepKeysOf);
  return found(fresh.deep, deepKeysOf(c), c);
}
