// The formula cell rule of design D3. The grid stale mark and the formula bar read it
// for each cell. The stale flag, the stale notice, the calculation chain drop, undo, and clear
// read it through the scan of `calc.ts`, which also counts a cell out of place inside another
// cell. The array range checks read a wrapped array or data table master too
// ({@link wrappedArrayRefs}), and the unshare of a shared master reads a wrapped child
// ({@link wrappedSharedChildren}). The copy and the cut refuse a wrapped formula through
// `cellMayHoldFormula`, and the formula bar shows a wrapped shared child with the text of its
// direct master. The structural edits and the sheet ops read every wrapped `x:f`
// ({@link wrappedFormulas}) and refuse an edit that would change one
// (`structure/wrapped-formulas.ts`). The sheet index reads only a direct `x:f`.
//
// Wrapped means inside content of the cell in another namespace: an `mc:AlternateContent`
// (ECMA-376 Part 3, 7.5) or an element of an ignorable namespace that `mc:ProcessContent`
// (7.3) unwraps, nested in any order. Each reader below reads both kinds.

import type { Element, Node } from '../package/tree.ts';
import { NS } from '../package/namespaces.ts';
import { attr } from '../package/query.ts';

/** The branches of a cell's wrappers that hold its formula and its cached value. */
interface WrappedBranches {
  /** The first branch with an `x:f`, of any kind: its `x:v` is the cached value. */
  readonly formula: Element | undefined;
  /** The selected formula branch if its text is readable on a compatibility path. */
  readonly shown: Element | undefined;
  readonly value: Element | undefined;
  /** Whether any wrapped `x:f` is a formula range master ({@link rangeMasterBlocker}). */
  readonly master: boolean;
  /** The `@ref` of the first formula range master of `formulas`. */
  readonly masterRef: string | undefined;
  /** The `@si` of each shared formula child (`t="shared"` with no `@ref`) of `formulas`. */
  readonly sharedChildren: readonly string[];
  /** The `@ref` of each array or data table master of `formulas`. */
  readonly arrayRefs: readonly string[];
  /** Every wrapped `x:f`: each of every branch, in branch order, then each other one. */
  readonly formulas: readonly Element[];
}

const branches = new WeakMap<Element, WrappedBranches>();
const NONE: WrappedBranches = {
  formula: undefined,
  shown: undefined,
  value: undefined,
  master: false,
  masterRef: undefined,
  sharedChildren: [],
  arrayRefs: [],
  formulas: [],
};

const isElement = (n: Node, ns: string, local: string): n is Element =>
  n.type === 'element' && n.ns === ns && n.local === local;

/**
 * Whether an `x:f` is the master of a formula range: an `@ref` with a `t` other than `normal`
 * (`ST_CellFormulaType`, Part 1, 18.18.6: a shared, array, or data table formula). In
 * `CT_CellFormula` (sml.xsd), `@t` has the default `normal`. The direct checks of a value edit and
 * this wrapped check read the same test.
 */
function isFormulaRangeMaster(f: Element | undefined): boolean {
  const t = attr(f, 't');
  return attr(f, 'ref') !== undefined && t !== undefined && t !== 'normal';
}

const isForeign = (n: Node): n is Element => n.type === 'element' && n.ns !== NS.x;
const isAlternate = (n: Node): n is Element => isElement(n, NS.mc, 'AlternateContent');

/**
 * The branches of the markup-compatibility content of a cell that hold the cell's formula and its
 * cached value: the first branch, in order, with an `x:f` child, and the first with an `x:v`
 * child and no `x:f` child. A branch is an `mc:Choice` or `mc:Fallback` of an
 * `mc:AlternateContent` (ECMA-376 Part 3, 7.5 to 7.7), or any other element in another namespace,
 * such as an element of an ignorable namespace that `mc:ProcessContent` names (7.3): a consumer
 * that unwraps it reads its children as children of the cell (9.2), so its `x:f` and `x:v` are
 * the formula and the value of the cell. It reads the children in another namespace of the cell
 * in document order. In each `mc:AlternateContent`, `mc:Fallback` comes first, as the branch that a consumer takes when it
 * understands no `mc:Choice` (ECMA-376 Part 3, Markup Compatibility, `AlternateContent`), then
 * each `mc:Choice` in document order. The engine understands no `@Requires` namespace of a
 * cell, so PPTX Editor's rule (`cascade/alternate-content.ts`: the first understood Choice, else
 * the Fallback) also takes the Fallback here. A Choice is still read after it, so a formula that
 * only a Choice holds counts, and the cell is never shown as a constant. The fixture
 * `wrapped-formula` measures the value of a Fallback; the other branch cases have no reference PDF
 * (approximation `wrapped-formula-values`). A branch comes before
 * the wrappers and the branches nested in it, at any depth and in any namespace alias, since the
 * test reads namespace names, not prefixes. The facts of formula ranges (`master`, `masterRef`,
 * `sharedChildren`, `arrayRefs`) read every `x:f` of {@link wrappedFormulas}, so that every copy of
 * the formula that a reader can take counts. It reads only the children of each wrapper and branch, with an
 * explicit stack, and it is cached for each cell element that has a wrapper child, so a layout
 * pays it once for each revision.
 */
function wrappedBranches(cell: Element): WrappedBranches {
  if (!cell.children.some(isForeign)) return NONE;
  const known = branches.get(cell);
  if (known) return known;
  const top = cell.children.filter(isForeign);
  let formula: Element | undefined;
  let shown: Element | undefined;
  let value: Element | undefined;
  let master = false;
  let masterRef: string | undefined;
  const sharedChildren: string[] = [];
  const arrayRefs: string[] = [];
  const formulas: Element[] = [];
  // Work items in reverse, so that the stack pops them in document order.
  // The last flag is true only on an uninterrupted AlternateContent path.
  const stack: [Element, boolean, boolean][] = top
    .reverse()
    .map((w) => [w, isAlternate(w), isAlternate(w)]);
  while (stack.length > 0) {
    const [el, wrapper, readable] = stack.pop()!;
    if (wrapper) {
      const kids = el.children.filter((n): n is Element => n.type === 'element' && n.ns === NS.mc);
      const ordered = [
        ...kids.filter((k) => k.local === 'Fallback'),
        ...kids.filter((k) => k.local === 'Choice'),
      ];
      for (let i = ordered.length - 1; i >= 0; i -= 1) stack.push([ordered[i]!, false, readable]);
      continue;
    }
    const fs = el.children.filter((k): k is Element => isElement(k, NS.x, 'f'));
    const hasF = fs.length > 0;
    // Never pair the stored result of the selected branch with the
    // formula of a later branch, even if only that later text is readable.
    if (!formula && hasF) {
      formula = el;
      if (readable) shown = el;
    }
    for (const f of fs) formulas.push(f);
    // A value next to another formula is that formula's result, so only a branch with no
    // formula gives a value to the formula of another branch.
    if (!value && !hasF && el.children.some((k) => isElement(k, NS.x, 'v'))) value = el;
    const nested = el.children.filter(isForeign);
    for (let i = nested.length - 1; i >= 0; i -= 1)
      stack.push([nested[i]!, isAlternate(nested[i]!), readable && isAlternate(nested[i]!)]);
  }
  // The branches read only what a branch walk reaches; the content walk reads every element in
  // another namespace, so the facts of formula ranges read both.
  const all = unionOf(formulas, foreignFormulaList(cell));
  for (const f of all) {
    const si = attr(f, 'si');
    const t = attr(f, 't');
    const ref = attr(f, 'ref');
    if (isFormulaRangeMaster(f)) {
      master = true;
      masterRef ??= ref;
    }
    if (t === 'shared' && ref === undefined && si !== undefined) sharedChildren.push(si);
    if ((t === 'array' || t === 'dataTable') && ref) arrayRefs.push(ref);
  }
  const found = {
    formula,
    shown,
    value,
    master,
    masterRef,
    sharedChildren,
    arrayRefs,
    formulas: all,
  };
  branches.set(cell, found);
  return found;
}

/** The words for the master kind in a refusal detail. A file can store any `@t` text. */
const MASTER_KIND: Readonly<Record<string, string>> = Object.assign(Object.create(null), {
  array: 'an array formula',
  dataTable: 'a data table formula',
});

/**
 * Why an edit that replaces a cell must be refused to keep a formula range whole, or undefined.
 * The cell holds an array or data table master in a direct `x:f`, or any formula range master
 * in an `mc:AlternateContent` branch. A direct shared master is not a reason: the edit unshares
 * it. The value edit, its batch, and the clear read this one test. They refuse a cell with a
 * formula in a branch for its child first (`cellChildBlocker`); the branch test keeps the range
 * whole also without that check.
 */
export function rangeMasterBlocker(cell: Element): string | undefined {
  if (wrappedBranches(cell).master)
    return 'holds the master of a formula range inside markup compatibility content';
  const f = cell.children.find((n): n is Element => isElement(n, NS.x, 'f'));
  const t = attr(f, 't');
  if (!isFormulaRangeMaster(f) || t === 'shared') return undefined;
  const kind = MASTER_KIND[t!] ?? 'a formula range';
  return `holds the master of ${kind}, which the editor cannot edit`;
}

/**
 * The `@ref` of the formula range master that a cell holds, in wrapped content first, as {@link rangeMasterBlocker} reads it, else in a direct `x:f`, or undefined. A refusal
 * names this range.
 */
export function rangeMasterRef(cell: Element): string | undefined {
  const wrapped = wrappedBranches(cell).masterRef;
  if (wrapped !== undefined) return wrapped;
  const f = cell.children.find((n): n is Element => isElement(n, NS.x, 'f'));
  return isFormulaRangeMaster(f) ? attr(f, 'ref') : undefined;
}

/**
 * The `@si` of each wrapped shared formula child of a cell: in an `mc:AlternateContent` branch or
 * in an `mc:ProcessContent` wrapper, at any depth. The unshare of a master reads only a direct
 * `x:f`, so it cannot rewrite such a child, and an edit of the master refuses
 * (`store/shared-formulas.ts`).
 */
export function wrappedSharedChildren(cell: Element): readonly string[] {
  return wrappedBranches(cell).sharedChildren;
}

/**
 * The `@ref` of each wrapped array or data table master of a cell, in an `mc:AlternateContent`
 * branch or in an `mc:ProcessContent` wrapper. The array range checks read them with the direct masters, so an edit, a clear, or a
 * copy inside such a range is refused as for a direct master.
 */
export function wrappedArrayRefs(cell: Element): readonly string[] {
  return wrappedBranches(cell).arrayRefs;
}

/** The `x:f` elements in the content in another namespace of each cell that has such content. */
const foreignFormulas = new WeakMap<Element, readonly Element[]>();
const NO_FORMULAS: readonly Element[] = Object.freeze([]);

/**
 * Every `x:f` under a child of a cell in another namespace, at any depth, through elements in
 * other namespaces only, in a fixed walk order. An element of an ignorable namespace (ECMA-376
 * Part 3, 7.2) that `mc:ProcessContent` (7.3) names is unwrapped, so its children become children
 * of the cell (9.2), and a consumer that does so reads such an `x:f` as the cell's formula. The
 * engine cannot know which consumer reads the file, so each one counts. The list holds the `x:f`
 * children of `mc:AlternateContent` branches too. An `x:f` under a SpreadsheetML element other
 * than the cell, such as `x:extLst`, is not in it. Each element is read once, with an explicit
 * stack, and the list is cached for each cell element that has such a child.
 */
function foreignFormulaList(cell: Element): readonly Element[] {
  if (!cell.children.some((n) => n.type === 'element' && n.ns !== NS.x)) return NO_FORMULAS;
  const known = foreignFormulas.get(cell);
  if (known) return known;
  const out: Element[] = [];
  const stack: Element[] = [];
  for (let i = cell.children.length - 1; i >= 0; i -= 1) {
    const n = cell.children[i]!;
    if (n.type === 'element' && n.ns !== NS.x) stack.push(n);
  }
  while (stack.length > 0) {
    const el = stack.pop()!;
    for (let i = el.children.length - 1; i >= 0; i -= 1) {
      const n = el.children[i]!;
      if (n.type !== 'element') continue;
      if (n.ns !== NS.x) stack.push(n);
    }
    for (const n of el.children) if (isElement(n, NS.x, 'f')) out.push(n);
  }
  const list = out.length > 0 ? Object.freeze(out) : NO_FORMULAS;
  foreignFormulas.set(cell, list);
  return list;
}

/**
 * Can a reader locate the formula without interpreting an unknown wrapper?
 * Read a direct `x:f` (CT_CellFormula, Part 1, 18.3.1.40) and the existing
 * AlternateContent paths. Keep the same rule for calculation and formula text.
 */
export function cellHasFormula(cell: Element): boolean {
  for (const n of cell.children) if (isElement(n, NS.x, 'f')) return true;
  return wrappedBranches(cell).shown !== undefined;
}

/**
 * A consumer can unwrap additional content (Part 3, 7.3 and 9.2). Protect
 * the cell, its stored result and references even when the formula text
 * has no unambiguous source in this reader.
 */
export function cellMayHoldFormula(cell: Element): boolean {
  let foreign = false;
  for (const n of cell.children) {
    if (n.type !== 'element') continue;
    if (n.ns !== NS.x) foreign = true;
    else if (n.local === 'f') return true;
  }
  // The list holds every `x:f` of a wrapper branch too, so it answers for both kinds.
  return foreign && foreignFormulaList(cell).length > 0;
}

/**
 * Every `x:f` child of every branch of a cell ({@link wrappedBranches}), nested wrappers
 * included, in branch order, then every other `x:f` in content in another namespace
 * ({@link foreignFormulaList}).
 * Each one is a copy of the cell's formula for one kind of reader, so an edit that changes the
 * formula changes each copy.
 */
export function wrappedFormulas(cell: Element): readonly Element[] {
  return wrappedBranches(cell).formulas;
}

/**
 * The `x:f` elements of `branch`, then each of `foreign` that `branch` does not hold. The branch
 * walk reads a subset of the elements that the content walk reads, so equal lengths mean equal
 * lists.
 */
function unionOf(branch: readonly Element[], foreign: readonly Element[]): readonly Element[] {
  if (foreign.length === branch.length) return branch;
  if (branch.length === 0) return foreign;
  const seen = new Set(branch);
  return Object.freeze([...branch, ...foreign.filter((f) => !seen.has(f))]);
}

/**
 * The `x:f` of the first `mc:Choice` or `mc:Fallback` that holds one, for the formula bar. It
 * shows no text from an `mc:ProcessContent` wrapper.
 */
export function wrappedFormula(cell: Element): Element | undefined {
  return wrappedBranches(cell).shown?.children.find((n): n is Element => isElement(n, NS.x, 'f'));
}

/**
 * The cached value of a wrapped formula: the `x:v` of the branch of the formula, else of the
 * first branch with an `x:v` and no `x:f`. A value never comes from the branch of another formula.
 */
export function wrappedValue(cell: Element): Element | undefined {
  const { formula, value } = wrappedBranches(cell);
  const isV = (n: Node): n is Element => isElement(n, NS.x, 'v');
  return formula?.children.find(isV) ?? value?.children.find(isV);
}
