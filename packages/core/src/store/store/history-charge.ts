// The retained weight of a history entry (change `workbook-action-performance`, task 4.3). A
// history entry holds inverse ops, never package snapshots (`document-store.ts`). An inverse op
// can hold content of an earlier revision: the row elements of `restoreRow`, and the parts of
// `restoreParts` and `restoreStyles`. That content shares most of its nodes with the current
// package, because an edit copies only the path to what it changes. So the charge of an entry is
// the weight of what its inverse ops hold and the package after the edit does not share: a walk
// that skips each subtree that both hold (`===`), and charges the nodes of the earlier revision
// that the later one replaced or removed.
//
// The charge follows what each entry holds, not the whole package difference. The shared string
// table is one example: an append writes a new table, but no inverse op restores it, because an
// undo keeps the appended items (`shared-strings.ts`). So the earlier table is not charged.
//
// The weights are an estimate of the bytes that the JavaScript heap retains, not a measured size
// (`openspec/changes/workbook-action-performance/diagnostics.md`, "Cache charges"). Method 1
// (`CHARGE_METHOD`): an element object, its id string, and its attribute, child and namespace
// lists; an attribute object and its value string; a text node, its id and its value. A string
// costs a header and two bytes for each code unit, and a list a header and one reference for
// each item. `CHARGE_FACTOR` multiplies the model, so that the charge covers more than the
// model counts.
//
// The walk reads the nodes that differ between the two revisions, and the child lists of the
// elements that differ. It never reads a shared subtree. Its cost is in the content that the
// edit replaced, which the edit itself already read or wrote. The charge reads each entry as
// it is and after an undo. When a redo can put back other content, it reads the entry once more,
// after that undo and a redo. Where an undo puts back rows of a part that a part restore of the
// same entry also puts back, the charge copies the row list of that part once (`withRows`), as
// the undo does.

import type { PackagePart, XlsxPackage } from '../package/package.ts';
import type { Element, Node, XmlPart } from '../package/tree.ts';
import { NS } from '../package/namespaces.ts';
import { countWork } from '../work-probe.ts';
import { sheetByName, workbookIndex } from '../workbook/workbook-index.ts';
import { sheetIndex } from '../workbook/sheet-index.ts';
import type { HistoryOp } from './ops.ts';
import type { HistoryCharge, HistoryMeta } from './history-record.ts';
// The test reader keeps its earlier import path.
export { historyTestRecorder } from './history-record.ts';
import { rowChange } from './calc.ts';
import { contentOf, effectsOf, type Content, type Effects } from './history-effects.ts';
// Defined as `true` in the package build, so each work probe below is dead code there
// (`work-probe.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/** The version of the weights below. A new method changes this number. */
export const CHARGE_METHOD = 1;

/** Bytes of each kind of storage, by method 1. */
const W = {
  element: 112,
  attr: 64,
  text: 48,
  string: 32,
  list: 32,
  ref: 8,
  char: 2,
  /** One inverse op object, with its fields. */
  op: 64,
} as const;

/** The factor over the model. */
export const CHARGE_FACTOR = 1.25;

const str = (s: string): number => W.string + W.char * s.length;
const list = (n: number): number => W.list + W.ref * n;

/** The nodes that the walk reads, and the list slots that it reads, for the work probe. */
let visits = 0;
let slots = 0;

/**
 * One walk of the content that one entry holds, against one other revision. Each element, text
 * node, list and attribute object is charged once, however many inverse ops hold it: `seen` keeps
 * the identities that the walk charged. It also keeps each identity that the walk found in the
 * other revision, which the package holds, so a later op that holds it charges nothing for it:
 * a row that a delete numbered again keeps the content of the row that it copies. `kept` keeps a set of each list of the other revision that the walk compared
 * with, so many ops on one row build that set once; the walks of one charge share these sets.
 */
interface Walk {
  readonly seen: Set<object>;
  readonly kept: Kept;
  /** The part roots and the copied elements whose shells the walk charged (`rootWeight`). */
  readonly shells: Set<Element>;
}

/** The sets of the lists that the walks of one charge compared with: they share them. */
type Kept = Map<readonly object[], ReadonlySet<object>>;

const newWalk = (kept: Kept): Walk => ({ seen: new Set(), kept, shells: new Set() });

/** Whether `walk` charged `o` before; marks it charged. */
function charged(walk: Walk, o: object): boolean {
  if (walk.seen.has(o)) return true;
  walk.seen.add(o);
  return false;
}

function keptOf(walk: Walk, items: readonly object[]): ReadonlySet<object> {
  let set = walk.kept.get(items);
  if (!set) {
    if (typeof __XLSX_SHIPPING__ === 'undefined') slots += items.length;
    set = new Set(items);
    walk.kept.set(items, set);
  }
  return set;
}

/** The weight of the attributes in `attrs` that `walk` has not charged, and of the list. */
function attrsWeight(walk: Walk, attrs: Element['attrs'], kept?: ReadonlySet<object>): number {
  if (charged(walk, attrs)) return 0;
  if (typeof __XLSX_SHIPPING__ === 'undefined') slots += attrs.length;
  let w = list(attrs.length);
  for (const a of attrs)
    if (kept?.has(a)) walk.seen.add(a);
    else if (!charged(walk, a)) w += W.attr + str(a.value);
  return w;
}

/** The weight of `node` and all that it holds, without what `walk` charged before. */
function weight(walk: Walk, node: Node): number {
  if (charged(walk, node)) return 0;
  if (typeof __XLSX_SHIPPING__ === 'undefined') visits += 1;
  if (node.type === 'text') return W.text + str(node.id) + str(node.value);
  let w = W.element + str(node.id) + attrsWeight(walk, node.attrs);
  if (!charged(walk, node.nsDecls)) w += list(node.nsDecls.length);
  if (!charged(walk, node.children)) {
    w += list(node.children.length);
    if (typeof __XLSX_SHIPPING__ === 'undefined') slots += node.children.length;
    for (const c of node.children) w += weight(walk, c);
  }
  return w;
}

/** The weight of what `old` holds and `cur` does not share, without what `walk` charged. */
function unshared(walk: Walk, old: Node, cur: Node | undefined): number {
  if (old === cur) {
    walk.seen.add(old);
    return 0;
  }
  if (!cur || old.type === 'text' || cur.type === 'text') return weight(walk, old);
  if (charged(walk, old)) return 0;
  if (typeof __XLSX_SHIPPING__ === 'undefined') visits += 1;
  // An element that an edit copied shares its id, its lists or its attributes with its copy.
  let w = W.element;
  if (old.id !== cur.id) w += str(old.id);
  if (old.nsDecls === cur.nsDecls) walk.seen.add(old.nsDecls);
  else if (!charged(walk, old.nsDecls)) w += list(old.nsDecls.length);
  if (old.attrs === cur.attrs) walk.seen.add(old.attrs);
  else w += attrsWeight(walk, old.attrs, keptOf(walk, cur.attrs));
  if (old.children === cur.children) {
    walk.seen.add(old.children);
    return w;
  }
  // A child list that the walk charged before was walked then.
  if (charged(walk, old.children)) return w;
  w += list(old.children.length);
  if (typeof __XLSX_SHIPPING__ === 'undefined') slots += old.children.length;
  return w + childrenWeight(walk, old.children, cur.children);
}

/**
 * The weight of the children in `olds` that `curs` does not hold, without what `walk` charged.
 * With `copied`, a child that an undo or a redo copies is charged by `copiedWeight`, against the
 * child of `curs` with its name. Each other old child that `curs` does not hold is compared with
 * its copy among the new children (`copyOf`).
 */
function childrenWeight(
  walk: Walk,
  olds: readonly Node[],
  curs: readonly Node[] | undefined,
  copied = false
): number {
  const kept = curs ? keptOf(walk, curs) : undefined;
  let w = 0;
  // The old children that the new list holds too: no new child is a copy of them.
  const had = new Set<Node>();
  // The old children that the new list does not hold, compared with their copies after the loop.
  const pending: Element[] = [];
  for (const c of olds) {
    if (copied && c.type === 'element' && COPIED.has(c.local)) {
      const same = curs && childNamed(curs, c.ns, c.local);
      w += copiedWeight(walk, c, same);
    } else if (kept?.has(c)) {
      had.add(c);
      walk.seen.add(c);
    } else if (!curs || c.type !== 'element') w += weight(walk, c);
    else pending.push(c);
  }
  if (pending.length === 0) return w;
  const fresh = freshOf(had, curs!);
  // The copies that keep content first; then each other old child pairs with the next new child
  // of its name that no copy claimed.
  const pairs = pending.map((c) => copyOf(fresh, c));
  innerCopies(fresh, pending, pairs);
  const claimed = new Set(pairs);
  pending.forEach((c, i) => {
    let pair = pairs[i];
    if (!pair) {
      const queue = fresh.named.get(nameOf(c));
      while (queue && queue.at < queue.items.length && claimed.has(queue.items[queue.at]))
        queue.at += 1;
      pair = queue?.items[queue.at];
      if (queue && pair) queue.at += 1;
    }
    w += pair ? unshared(walk, c, pair) : weight(walk, c);
  });
  return w;
}

const nameOf = (el: Element): string => `${el.ns} ${el.local}`;

/** The first element of `kids` with this name; the work probe counts each child that it reads. */
function childNamed(kids: readonly Node[], ns: string, local: string): Element | undefined {
  for (let i = 0; i < kids.length; i += 1) {
    const k = kids[i]!;
    if (k.type === 'element' && k.ns === ns && k.local === local) {
      if (typeof __XLSX_SHIPPING__ === 'undefined') slots += i + 1;
      return k;
    }
  }
  if (typeof __XLSX_SHIPPING__ === 'undefined') slots += kids.length;
  return undefined;
}

/** The value of the unprefixed attribute `local`; the work probe counts each attribute read. */
function attrNamed(el: Element | undefined, local: string): string | undefined {
  if (!el) return undefined;
  for (let i = 0; i < el.attrs.length; i += 1) {
    const a = el.attrs[i]!;
    if (a.ns === '' && a.local === local) {
      if (typeof __XLSX_SHIPPING__ === 'undefined') slots += i + 1;
      return a.value;
    }
  }
  if (typeof __XLSX_SHIPPING__ === 'undefined') slots += el.attrs.length;
  return undefined;
}

/**
 * The keys of the content that a copy keeps from the element that it copies: its child list,
 * its first child, and the child list of that child. An edit copies the path to what it
 * changes, so a copy keeps its child list, its first child, or a copy of its first child that
 * keeps the child list below it. An empty list is no key: two elements can share one.
 */
function keysOf(el: Element): readonly object[] {
  const first = el.children[0];
  if (!first) return [];
  if (typeof __XLSX_SHIPPING__ === 'undefined') slots += 1;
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
  if (typeof __XLSX_SHIPPING__ === 'undefined') slots += el.children.length;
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
  if (typeof __XLSX_SHIPPING__ === 'undefined') slots += el.children.length;
  const keys: object[] = [];
  for (const k of el.children) {
    if (k.type !== 'element') continue;
    if (typeof __XLSX_SHIPPING__ === 'undefined') slots += k.children.length;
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
interface Fresh {
  readonly held: Map<object, Element | null>;
  /** By the keys of every child of each, made when an old child has no other key. */
  inner?: Map<object, Element | null>;
  /** By the keys of every grandchild of each, made when an old child has no other key. */
  deep?: Map<object, Element | null>;
  readonly named: Map<string, { readonly items: Element[]; at: number }>;
}

/** Maps each key to `x`, or to `null` when another element holds it too. */
function hold(map: Map<object, Element | null>, keys: readonly object[], x: Element): void {
  for (const k of keys) {
    const other = map.get(k);
    if (other === undefined) map.set(k, x);
    else if (other !== x) map.set(k, null);
  }
}

function freshOf(had: ReadonlySet<Node>, curs: readonly Node[]): Fresh {
  if (typeof __XLSX_SHIPPING__ === 'undefined') slots += curs.length;
  const held = new Map<object, Element | null>();
  const named = new Map<string, { readonly items: Element[]; at: number }>();
  for (const x of curs) {
    if (x.type !== 'element' || had.has(x)) continue;
    const queue = named.get(nameOf(x));
    if (queue) queue.items.push(x);
    else named.set(nameOf(x), { items: [x], at: 0 });
    hold(held, keysOf(x), x);
  }
  return { held, named };
}

/** The element that `map` gives for the first key of `keys`, with the name of `c`. */
function found(
  map: ReadonlyMap<object, Element | null>,
  keys: readonly object[],
  c: Element
): Element | undefined {
  for (const k of keys) {
    const x = map.get(k);
    if (x && x.ns === c.ns && x.local === c.local) return x;
  }
  return undefined;
}

/**
 * The copy of the old element `c` among the new children: the one new child that keeps its
 * child list, its first child or the child list of that child (`keysOf`). An edit that
 * renumbers rows or cells copies them, so a deleted or inserted sibling shifts the copies.
 */
function copyOf(fresh: Fresh, c: Element): Element | undefined {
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
function innerCopies(fresh: Fresh, pending: readonly Element[], pairs: (Element | undefined)[]) {
  const olds = new Map<string, number>();
  for (const [i, c] of pending.entries())
    if (!pairs[i]) olds.set(nameOf(c), (olds.get(nameOf(c)) ?? 0) + 1);
  if (olds.size === 0) return;
  // The unclaimed new children of each name, counted once.
  const claimed = new Set(pairs);
  const news = new Map<string, number>();
  for (const name of olds.keys())
    news.set(
      name,
      fresh.named.get(name)?.items.reduce((n, x) => (claimed.has(x) ? n : n + 1), 0) ?? 0
    );
  const keyMap = (keys: (el: Element) => readonly object[]) => {
    const map = new Map<object, Element | null>();
    for (const { items } of fresh.named.values()) for (const x of items) hold(map, keys(x), x);
    return map;
  };
  for (const [i, c] of pending.entries()) {
    if (pairs[i] || c.children.length === 0) continue;
    const name = nameOf(c);
    if (olds.get(name)! < 2 && news.get(name)! < 2) continue;
    // With one child, the keys of the children are the keys of `keysOf`.
    if (c.children.length > 1) {
      fresh.inner ??= keyMap(innerKeysOf);
      pairs[i] = found(fresh.inner, innerKeysOf(c), c);
      if (pairs[i]) continue;
    }
    // A row (`x:row`, CT_Row, 18.3.1.73) copy can keep only the grandchildren: the values of its
    // cells. A cell keeps its value as a child, which `innerKeysOf` reads.
    if (c.kind !== 'row') continue;
    fresh.deep ??= keyMap(deepKeysOf);
    pairs[i] = found(fresh.deep, deepKeysOf(c), c);
  }
}

/**
 * The children of a part root that an undo or a redo copies, where it puts back other content
 * as it was: `x:sheetData` (CT_SheetData, ECMA-376 Part 1, 18.3.1.80), which a row restore
 * copies (`restore-rows.ts`), `x:dimension` (CT_SheetDimension, 18.3.1.35), which a used-range
 * restore copies (`dimension.ts`), and `x:calcPr` (CT_CalcPr, 18.2.2), whose stale-value flag
 * an undo or a redo can set (`ops.ts`). A copy of the root holds them too.
 */
const COPIED: ReadonlySet<string> = new Set(['sheetData', 'dimension', 'calcPr']);

/**
 * The weight of a copied child `old` of a part root, against `cur`, the child with its name. Its
 * shell is charged for each root that holds it: two roots of one part can share it, and an undo
 * or a redo of another entry copies it in the root that the package holds then, not in the
 * others. Below the shell, each node is charged once.
 */
function copiedWeight(walk: Walk, old: Element, cur: Element | undefined): number {
  if (typeof __XLSX_SHIPPING__ === 'undefined') {
    visits += 1;
    slots += old.attrs.length;
  }
  let w = W.element + list(old.children.length) + list(old.attrs.length);
  for (const a of old.attrs) w += W.attr + str(a.value);
  if (!cur || old.id !== cur.id) w += str(old.id);
  if (!cur || old.nsDecls !== cur.nsDecls) w += list(old.nsDecls.length);
  if (walk.shells.has(old)) return w;
  walk.shells.add(old);
  // The shell is charged: the walk does not charge it again.
  charged(walk, old);
  charged(walk, old.children);
  charged(walk, old.attrs);
  for (const a of old.attrs) charged(walk, a);
  charged(walk, old.nsDecls);
  if (cur && old.children === cur.children) {
    walk.seen.add(old.children);
    return w;
  }
  if (typeof __XLSX_SHIPPING__ === 'undefined') slots += old.children.length;
  return w + childrenWeight(walk, old.children, cur?.children);
}

/**
 * The weight of a part root `old` that an entry holds, against `cur`, the root of that part in
 * the other revision. The root and its copied children are charged by their shells; below
 * them, the walk charges what `cur` does not share.
 */
function rootWeight(walk: Walk, old: Element, cur: Element | undefined): number {
  if (walk.shells.has(old)) return 0;
  walk.shells.add(old);
  if (typeof __XLSX_SHIPPING__ === 'undefined') visits += 1;
  // A copy of the root has a child list of its own.
  let w = W.element + list(old.children.length);
  charged(walk, old);
  charged(walk, old.children);
  if (!cur || old.id !== cur.id) w += str(old.id);
  if ((!cur || old.nsDecls !== cur.nsDecls) && !charged(walk, old.nsDecls))
    w += list(old.nsDecls.length);
  if (!cur || old.attrs !== cur.attrs)
    w += attrsWeight(walk, old.attrs, cur ? keptOf(walk, cur.attrs) : undefined);
  if (typeof __XLSX_SHIPPING__ === 'undefined') slots += old.children.length;
  return w + childrenWeight(walk, old.children, cur?.children, true);
}

/** The weight of what content `held` holds and content `other` does not share. */
function contentWeight(walk: Walk, held: Content | undefined, other: Content | undefined): number {
  if (!held) return 0;
  if (!('type' in held)) return held === other || charged(walk, held) ? 0 : held.bytes.byteLength;
  return rootWeight(walk, held, other && 'type' in other ? other : undefined);
}

/**
 * An inverse op as the charge reads it. `part` is the name of the part that holds the row or the
 * content. Content may be a copy that the charge made (`withRows`).
 */
type Step =
  | { readonly kind: 'row'; readonly part: string; readonly row: number; readonly node?: Element }
  | {
      readonly kind: 'parts';
      readonly restores: readonly { readonly part: string; readonly content?: Content }[];
    }
  | {
      /** `setDimension`, which puts back `x:dimension/@ref` of a sheet. */
      readonly kind: 'dim';
      readonly part: string;
      readonly sheet: string;
      readonly ref: string;
    }
  | { readonly kind: 'other'; readonly weight: number };

/** The weight of a `setDimension` op object and its JSON text. */
const dimWeight = (sheet: string, ref: string): number =>
  W.op + W.char * JSON.stringify({ op: 'setDimension', sheet, ref }).length;

/** `x:dimension/@ref` of a part root. */
const dimensionOf = (root: Content | undefined): string | undefined =>
  root && 'type' in root
    ? attrNamed(childNamed(root.children, NS.x, 'dimension'), 'ref')
    : undefined;

/** The content of the touched parts of a revision. */
interface Revision {
  root(part: string): Content | undefined;
  row(part: string, row: number): Element | undefined;
  /** Every part, for the chain drop (`history-effects.ts`). */
  parts(): ReadonlyMap<string, PackagePart>;
}

/** The rows of the copies that `withRows` made: the content that each copies, and its rows. */
type Copies = Map<Element, { readonly base: Content | undefined; readonly rows: RowMap }>;
type RowMap = ReadonlyMap<number, Element | undefined>;

/**
 * The content of a part after row restores and a used-range restore: `base`, with each row of
 * `rows` put back in `x:sheetData` (CT_SheetData, ECMA-376 Part 1, 18.3.1.80), as a row restore
 * does it (`restore-rows.ts`, `ops.ts`), and with `dim` as `x:dimension/@ref` (CT_SheetDimension,
 * 18.3.1.35), as `withDimensionRef` does it. Each restore copies the part root, and the element
 * that it changes, with new lists, so the copies here are new objects that share all else with
 * `base`. A row with no `@r` takes the number after the row before it (CT_Row, 18.3.1.73).
 */
function withRows(
  base: Content | undefined,
  rows: RowMap,
  dim: string | undefined,
  copies: Copies
): Content | undefined {
  if ((rows.size === 0 && dim === undefined) || !base || !('type' in base)) return base;
  if (typeof __XLSX_SHIPPING__ === 'undefined') slots += base.children.length;
  const dimension = dim === undefined ? undefined : childNamed(base.children, NS.x, 'dimension');
  if (dimension && typeof __XLSX_SHIPPING__ === 'undefined') slots += dimension.attrs.length;
  const sized: Element | undefined = dimension && {
    ...dimension,
    attrs: dimension.attrs.map((a) =>
      a.ns === '' && a.local === 'ref' ? { ...a, value: dim! } : a
    ),
  };
  const sheetData = rows.size === 0 ? undefined : childNamed(base.children, NS.x, 'sheetData');
  const data = sheetData && { ...sheetData, children: rowsOf(sheetData, rows) };
  if (!sized && !data) return base;
  const copy: Element = {
    ...base,
    children: base.children.map((c) =>
      c === sheetData && data ? data : c === dimension && sized ? sized : c
    ),
  };
  copies.set(copy, { base, rows: data ? rows : new Map() });
  return copy;
}

/** The children of `sheetData` with each row of `rows` put back (`withRows`). */
function rowsOf(sheetData: Element, rows: RowMap): Node[] {
  if (typeof __XLSX_SHIPPING__ === 'undefined') slots += sheetData.children.length;
  const pending = [...rows.keys()].sort((a, b) => a - b);
  let next = 0;
  const children: Node[] = [];
  const insertUpTo = (limit: number) => {
    for (; next < pending.length && pending[next]! < limit; next += 1) {
      const node = rows.get(pending[next]!);
      if (node) children.push(node);
    }
  };
  let lastRow = 0;
  for (const node of sheetData.children) {
    if (node.type !== 'element' || node.kind !== 'row') {
      children.push(node);
      continue;
    }
    const raw = attrNamed(node, 'r');
    lastRow = raw === undefined ? lastRow + 1 : Number(raw);
    insertUpTo(lastRow);
    if (!rows.has(lastRow)) children.push(node);
    else {
      const put = rows.get(lastRow);
      if (put) children.push(put);
      if (pending[next] === lastRow) next += 1;
    }
  }
  insertUpTo(Infinity);
  return children;
}

/** The state of a part during an undo: the content that a part restore put back, and the rows
 * that row restores put back after it. */
interface State {
  base: Content | undefined;
  rows: Map<number, Element | undefined>;
  /** The `x:dimension/@ref` that a used-range restore put back after it. */
  dim?: string;
}

/** The weights of `steps` against `after`, the revision that they undo. */
interface Sides {
  /** What the steps hold. */
  readonly undo: number;
  /** What their inverse holds, once an undo applies them. */
  readonly redo: number;
  /** Their inverse, in op order. */
  readonly inverse: readonly Step[];
  /** The revision after the undo. */
  readonly before: Revision;
  /** Whether an effect of the undo copied a part that it put back (`history-effects.ts`). */
  readonly copied: boolean;
  /** Whether the undo set the stale flag at its end, after a value change. */
  readonly ended: boolean;
}

/**
 * The weights of `steps` against `after`. The undo applies the steps in order, and a run of row
 * steps of one part in one pass, as `applyOps` does: the last step of a row in the run wins, and
 * the inverse holds the row in place before the run. The inverse of a part step holds the part in
 * place. `rowIn` reads a row of a part content, and `kept` holds the list sets that the walks
 * share. With `undoSide` false, `undo` is not computed.
 *
 * The undo applies the effects of `applyOps` (`history-effects.ts`): the stale flag in a workbook
 * part without it that a restore puts back over one with it; at its end, the chain drop, and the
 * stale flag after a value change with a formula.
 */
function sides(
  steps: readonly Step[],
  after: Revision,
  rowIn: (root: Content | undefined, row: number) => Element | undefined,
  copies: Copies,
  kept: Kept,
  undoSide: boolean,
  effects: Effects
): Sides {
  const stateOf = (states: Map<string, State>, part: string): State => {
    let state = states.get(part);
    if (!state) {
      state = { base: after.root(part), rows: new Map() };
      states.set(part, state);
    }
    return state;
  };
  const rowOf = (state: State, row: number): Element | undefined =>
    state.rows.has(row) ? state.rows.get(row) : rowIn(state.base, row);
  const undoWalk = newWalk(kept);
  const redoWalk = newWalk(kept);
  let undo = list(steps.length);
  // The list of the inverse ops, charged when their number is known.
  let redo = 0;
  // The inverse of each step, newest first, as `applyOps` orders it.
  const inverse: Step[][] = [];
  // The state of each part as the undo reaches each step, and after the undo at the end.
  const states = new Map<string, State>();
  // Each row that a run of row steps replaced, and the row that it put back: whether the undo
  // changes a value.
  const changes: [Element | undefined, Element | undefined][] = [];
  let copied = false;
  let ended = false;
  for (let i = 0; i < steps.length;) {
    const step = steps[i]!;
    if (step.kind === 'row') {
      // A run of row steps of one part.
      let end = i + 1;
      while (end < steps.length) {
        const next = steps[end]!;
        if (next.kind !== 'row' || next.part !== step.part) break;
        end += 1;
      }
      const state = stateOf(states, step.part);
      const held = new Map<number, Element | undefined>();
      for (let k = i; k < end; k += 1) {
        const s = steps[k] as Extract<Step, { kind: 'row' }>;
        undo += W.op;
        redo += W.op;
        if (undoSide && s.node) undo += unshared(undoWalk, s.node, after.row(s.part, s.row));
        if (!held.has(s.row)) held.set(s.row, rowOf(state, s.row));
      }
      const out: Step[] = [];
      for (const [row, node] of held)
        out.push({ kind: 'row', part: step.part, row, ...(node ? { node } : {}) });
      // The inverse of the run holds one op for each row: the others are charged as op objects.
      redo -= W.op * (end - i - held.size);
      for (let k = i; k < end; k += 1) {
        const s = steps[k] as Extract<Step, { kind: 'row' }>;
        state.rows.set(s.row, s.node);
      }
      for (const [row, node] of held) changes.push([node, state.rows.get(row)]);
      inverse.push(out);
      i = end;
    } else if (step.kind === 'parts') {
      undo += W.op + list(step.restores.length);
      redo += W.op + list(step.restores.length);
      const out: { part: string; content?: Content }[] = [];
      for (const r of step.restores) {
        undo += W.op;
        redo += W.op;
        if (undoSide) undo += contentWeight(undoWalk, r.content, after.root(r.part));
        const state = stateOf(states, r.part);
        const held = withRows(state.base, state.rows, state.dim, copies);
        out.push({ part: r.part, ...(held ? { content: held } : {}) });
        // A workbook part without the stale flag over one with it: `restoreParts` keeps it.
        state.base = r.content;
        const main = r.part === effects.main;
        if (main && effects.stale(held) === true && effects.stale(r.content) === false)
          state.base = effects.flagged(r.content as Element) ?? r.content;
        copied ||= state.base !== r.content;
        state.rows = new Map();
        state.dim = undefined;
      }
      inverse.push([{ kind: 'parts', restores: out }]);
      i += 1;
    } else if (step.kind === 'dim') {
      // A used-range restore that changes `@ref` holds the `@ref` in place; one that changes
      // nothing has no inverse.
      undo += dimWeight(step.sheet, step.ref);
      const state = stateOf(states, step.part);
      const now = state.dim ?? dimensionOf(state.base);
      if (now !== undefined && now !== step.ref) {
        redo += dimWeight(step.sheet, now);
        inverse.push([{ kind: 'dim', part: step.part, sheet: step.sheet, ref: now }]);
        state.dim = step.ref;
      } else inverse.push([]);
      i += 1;
    } else {
      undo += W.op + step.weight;
      redo += W.op + step.weight;
      inverse.push([step]);
      i += 1;
    }
  }
  const roots = new Map<string, Content | undefined>();
  let parts: Map<string, PackagePart> | undefined;
  const before: Revision = {
    root(part) {
      const state = states.get(part);
      if (!state) return after.root(part);
      if (!roots.has(part)) roots.set(part, withRows(state.base, state.rows, state.dim, copies));
      return roots.get(part);
    },
    row(part, row) {
      const state = states.get(part);
      return state ? rowOf(state, row) : after.row(part, row);
    },
    parts() {
      if (parts) return parts;
      parts = new Map(after.parts());
      effects.count(parts.size + states.size);
      for (const name of states.keys()) {
        const content = before.root(name);
        if (!content) parts.delete(name);
        else if (!('type' in content)) parts.set(name, content);
        else parts.set(name, { kind: 'xml', partName: name, xml: effects.xmlPart(content, name) });
      }
      return parts;
    },
  };
  // What an effect of the undo put back in place of what the steps put back.
  const replace = (part: string, content: Content | undefined) => {
    const state = stateOf(states, part);
    state.base = content;
    state.rows = new Map();
    state.dim = undefined;
    roots.delete(part);
    parts = undefined;
    copied = true;
  };
  // The effects at the end, in the order of `applyOps`. The chain drop reads the parts only when
  // the steps put back a part that can name the chain part.
  if (effects.chainRefs.some((part) => states.has(part))) {
    const formula = changes.some(([from, to]) => rowChange(from, to, effects.count).formula);
    for (const [part, now] of effects.chain(before.parts(), formula) ?? [])
      replace(part, contentOf(now));
  }
  // The stale flag. Without it after the undo, the package before the undo had none after a value
  // change, so it had no formula, and the formulas after the undo are in what the steps put back.
  // The formulas are read first: most entries put back none, and then no row is compared.
  const book = effects.main === undefined ? undefined : states.get(effects.main);
  if (
    book &&
    effects.stale(book.base) === false &&
    [...states].some(([part, state]) =>
      effects.formula(state.rows.values(), state.base === after.root(part) ? undefined : state.base)
    ) &&
    changes.some(([from, to]) => rowChange(from, to, effects.count).value)
  ) {
    const copy = effects.flagged(book.base as Element);
    if (copy) replace(effects.main!, copy);
    ended = copy !== undefined;
  }
  // The content that the inverse holds, in its op order, as the charge of the moved entry reads
  // it: content that several ops hold is charged where the first op holds it.
  const flat = inverse.reverse().flat();
  redo += list(flat.length);
  for (const step of flat)
    if (step.kind === 'row') {
      if (step.node) redo += unshared(redoWalk, step.node, before.row(step.part, step.row));
    } else if (step.kind === 'parts')
      for (const r of step.restores)
        redo += contentWeight(redoWalk, r.content, before.root(r.part));
  return { undo, redo, inverse: flat, before, copied, ended };
}

/** The weight of the label, the selections and the reference edit of an entry. */
function metaWeight(meta: HistoryMeta): number {
  let w = meta.label === undefined ? 0 : str(meta.label);
  for (const v of [meta.selectionBefore, meta.selectionAfter, meta.references])
    if (v !== undefined) w += W.op + W.char * JSON.stringify(v).length;
  return w;
}

/**
 * The charge in bytes of a history entry with the inverse `ops` against `after`, the package
 * that the entry undoes, times `CHARGE_FACTOR`, rounded up.
 *
 * `undo` is the weight of what the ops hold and `after` does not share. A row of `restoreRow`
 * is compared with the row of the same number in `after`, and a part of `restoreParts` or
 * `restoreStyles` with the part of the same name.
 *
 * `redo` is the weight of what the entry holds once an undo applies it. The inverse of each op
 * holds the row or part that was in place. The charge follows the state of each part through
 * the ops: the content that the last part restore put back (at first, the content in `after`),
 * and the rows that row restores put back after it. A row in place is one of those rows, or the
 * row in that content. A part in place is that content, or, after row restores, a copy of it
 * with those rows (`withRows`). Each is compared with the state after the last op, which is the
 * package after the undo.
 *
 * `again` is the same weight one move later: of the inverse of that inverse, once a redo applies
 * it. It can differ from `undo`: a redo puts back copies where the edit shared content, and an
 * undo drops a row that a run of row ops puts back twice.
 *
 * `redoAgain` is `redo` one round later. An undo can set the stale flag of the workbook part with
 * no inverse (`Flag`), and a restore of that part keeps it. A flag that the undo set at its end
 * stays after the redo, so a second undo holds more. Later moves repeat `redoAgain` and `again`.
 * So an entry whose four weights fit moves between the stacks with no refusal.
 *
 * Content that several ops hold is charged once in each direction. Any other op is charged by
 * the length of its JSON text, and so is `meta`.
 */
export function inverseCharge(
  ops: readonly HistoryOp[],
  after: XlsxPackage,
  meta: HistoryMeta = {}
): HistoryCharge {
  if (typeof __XLSX_SHIPPING__ === 'undefined') {
    visits = 0;
    slots = 0;
  }
  const index = workbookIndex(after);
  const stylesPart = index?.stylesPart;
  // The XML part of each part root, for its sheet index.
  const xmlOf = new Map<Element, XmlPart>();
  const copies: Copies = new Map();
  const rowIn = (root: Content | undefined, row: number): Element | undefined => {
    if (!root || !('type' in root)) return undefined;
    const copy = copies.get(root);
    if (copy) return copy.rows.has(row) ? copy.rows.get(row) : rowIn(copy.base, row);
    const xml = xmlOf.get(root);
    return xml ? sheetIndex(xml).rows.get(row - 1) : undefined;
  };
  const revision: Revision = {
    root(part) {
      const p = after.parts.get(part);
      if (p?.kind === 'xml') xmlOf.set(p.xml.root, p.xml);
      return contentOf(p);
    },
    row(part, row) {
      return rowIn(revision.root(part), row);
    },
    parts: () => after.parts,
  };
  // The workbook index as the undo reaches each op: a restore of the workbook part, of a
  // relationship part or of the content types can rename, add or remove a sheet, so a later
  // row restore or used-range restore names its sheet in the workbook that it put back. The
  // restores collect in one overlay, and the index is made again only when a later row or
  // used-range restore needs it; the work probe counts each part that it copies then.
  let names = index;
  let stale = false;
  const restored = new Map<string, PackagePart | null>();
  const partOf = (sheet: string): string => {
    if (stale) {
      const parts = new Map(after.parts);
      for (const [name, part] of restored)
        if (part) parts.set(name, part);
        else parts.delete(name);
      if (typeof __XLSX_SHIPPING__ === 'undefined') slots += after.parts.size + restored.size;
      names = workbookIndex({ parts });
      stale = false;
    }
    return (names && sheetByName(names, sheet)?.partName) ?? `\0${sheet}`;
  };
  const steps: Step[] = [];
  for (const op of ops) {
    if (op.op === 'restoreRow') {
      const part = partOf(op.sheet);
      steps.push({ kind: 'row', part, row: op.row, ...(op.node ? { node: op.node } : {}) });
    } else if (op.op === 'setDimension') {
      steps.push({ kind: 'dim', part: partOf(op.sheet), sheet: op.sheet, ref: op.ref });
    } else if (op.op === 'restoreParts') {
      let named = false;
      steps.push({
        kind: 'parts',
        restores: op.parts.map((r) => {
          if (r.part?.kind === 'xml') xmlOf.set(r.part.xml.root, r.part.xml);
          restored.set(r.partName, r.part);
          named ||=
            r.partName === index?.mainPart ||
            r.partName.endsWith('.rels') ||
            r.partName === '/[Content_Types].xml';
          const content = contentOf(r.part);
          return { part: r.partName, ...(content ? { content } : {}) };
        }),
      });
      if (named) stale = true;
    } else if (op.op === 'restoreStyles') {
      const content = contentOf(op.part);
      steps.push({
        kind: 'parts',
        restores: stylesPart ? [{ part: stylesPart, ...(content ? { content } : {}) }] : [],
      });
    } else steps.push({ kind: 'other', weight: W.char * JSON.stringify(op).length });
  }
  const count = (n: number) => {
    if (typeof __XLSX_SHIPPING__ === 'undefined') slots += n;
  };
  const effects = effectsOf(index?.mainPart, xmlOf, count, { ...W, str });
  const kept: Kept = new Map();
  const first = sides(steps, revision, rowIn, copies, kept, true, effects);
  // A redo puts back the content that the entry holds, so the entry holds `undo` again, with three
  // exceptions. A part that the entry restores both whole and by rows gets copies from an undo
  // or a redo (`withRows`). A run of row ops that puts back one row twice keeps only the first
  // row in its inverse. An effect of the undo copies a part that it put back, which the redo
  // then holds (`history-effects.ts`). In each case, the charge reads the inverse once more.
  const rowParts = new Set<string>();
  for (const step of steps) if (step.kind === 'row' || step.kind === 'dim') rowParts.add(step.part);
  const mixed = steps.some(
    (step) => step.kind === 'parts' && step.restores.some((r) => rowParts.has(r.part))
  );
  const second =
    mixed || first.copied || first.inverse.length !== steps.length
      ? sides(first.inverse, first.before, rowIn, copies, kept, false, effects)
      : undefined;
  const again = second ? second.redo : first.undo;
  // After a flag that the undo set at its end, the charge reads the inverse of the redo again.
  const redoAgain =
    second && first.ended
      ? sides(second.inverse, second.before, rowIn, copies, kept, false, effects).redo
      : first.redo;
  // A later transaction can set the stale flag, and then a move puts back flagged copies of the
  // workbook part: `room` for each one that the entry restores (`history-effects.ts`).
  const main = index?.fullCalcOnLoad === false ? index.mainPart : undefined;
  const books = steps.flatMap((step) =>
    step.kind === 'parts' ? step.restores.filter((r) => r.part === main).map((r) => r.content) : []
  );
  let most = 0;
  if (books.length > 0)
    for (const b of [revision.root(main!), ...books]) most = Math.max(most, effects.room(b));
  const room = books.length * most;
  if (typeof __XLSX_SHIPPING__ === 'undefined') {
    countWork('historyChargeNodes', visits);
    countWork('historyChargeSlots', slots);
  }
  const bytes = (w: number) => Math.ceil((w + metaWeight(meta)) * CHARGE_FACTOR);
  return {
    undo: bytes(first.undo),
    redo: bytes(first.redo),
    again: bytes(again),
    redoAgain: bytes(redoAgain),
    staleRoom: Math.ceil(room * CHARGE_FACTOR),
  };
}

/**
 * True when `ops`, the inverse of an entry against `after`, restore the shared string table
 * part (`x:sst`, CT_Sst, ECMA-376 Part 1, 18.4.9) whole: the entry that created or replaced it.
 * Its undo puts the earlier table back, so its redo entry then holds the table as the package
 * holds it: with the items that later edits appended, which their undos keep.
 */
export function holdsSharedStrings(ops: readonly HistoryOp[], after: XlsxPackage): boolean {
  const name = workbookIndex(after)?.sharedStringsPart;
  return (
    name !== undefined &&
    ops.some((op) => op.op === 'restoreParts' && op.parts.some((r) => r.partName === name))
  );
}

/**
 * The charged bytes that the shared string table of `after` holds and that of `before` does not
 * share, times `CHARGE_FACTOR`: each new item, each new reference of the item list, and the
 * longer attribute values. An entry that `holdsSharedStrings` holds that much more after its
 * undo. The work probe counts the items of both lists.
 */
export function sharedStringsGrowth(before: XlsxPackage, after: XlsxPackage): number {
  const name = workbookIndex(after)?.sharedStringsPart;
  const next = name === undefined ? undefined : contentOf(after.parts.get(name));
  const prev = name === undefined ? undefined : contentOf(before.parts.get(name));
  if (!next || next === prev || !('type' in next)) return 0;
  const old = prev && 'type' in prev ? prev : undefined;
  if (typeof __XLSX_SHIPPING__ === 'undefined') {
    visits = 0;
    slots = next.children.length + (old?.children.length ?? 0);
  }
  const walk = newWalk(new Map());
  const had = new Set<Node>(old?.children ?? []);
  const attrs = (el: Element | undefined) =>
    el ? el.attrs.reduce((w, a) => w + W.attr + str(a.value), list(el.attrs.length)) : 0;
  let w = Math.max(
    0,
    list(next.children.length) - list(old?.children.length ?? 0) + attrs(next) - attrs(old)
  );
  for (const x of next.children) if (!had.has(x)) w += weight(walk, x);
  if (typeof __XLSX_SHIPPING__ === 'undefined') {
    countWork('historyChargeNodes', visits);
    countWork('historyChargeSlots', slots);
  }
  return Math.ceil(w * CHARGE_FACTOR);
}
