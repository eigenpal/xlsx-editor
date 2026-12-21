// The stored cells inside a report location or a source range, for the report preview (change
// `workbook-pivot-tables`, task 1.4). The walk visits only the cells that the sheet index holds
// in the rows of the range: a range that names the whole grid costs the cells that exist, never
// the cells that it names (AGENTS.md, "Security", "Resource limits").
//
// A cell counts as stored output when it holds a value or a formula as a child: an `x:v`, an
// `x:is`, or an `x:f` (children of `CT_Cell`, ECMA-376 Part 1, 18.3.1.4). A child element in
// another namespace is markup compatibility content (ECMA-376 Part 3): which `mc:Choice` or
// `mc:Fallback` is selected (Part 3, 9.3), and whether an element of an ignorable namespace
// (Part 3, 7.2) is ignored or unwrapped (Part 3, 9.2), depend on the configuration of the
// reading application. So an `x:v`, `x:is`, or `x:f` inside such an element is a stored result
// that core cannot resolve (`wrapped`), and such an element with none of them inside, such as an
// ignorable note or an empty `mc:Choice`, holds no stored result. The change check is wider: a
// cell with any child element in another namespace takes part in it, and two cells hold the same
// stored content when their `@t` and all their child elements are equal, in order. A format change
// (`@s`) is not a content change. A shared string cell (`@t="s"`, `ST_CellType`, 18.18.11) stores an index
// into the shared string table (`x:sst`, 18.4.9), and two revisions can have other tables, so
// the comparison reads the `x:si` item (18.4.8) that each index names, never the index alone.
//
// Formulas: a cell can hold the result of a formula that another cell holds. The master cell of
// an array formula, a data table, or a shared formula states the range that the formula applies
// to (`x:f/@ref`, `CT_CellFormula`, 18.3.1.40; `@t`, `ST_CellFormulaType`, 18.18.6); the other
// cells of an array or a data table hold no `x:f`. So a range holds a formula result when a cell
// in it holds a formula, or when the `@ref` of a formula anywhere on the sheet meets it. A
// formula that the reader cannot see whole (inside `mc:AlternateContent`, or with an `@ref` that
// is not one range) counts as meeting every range.
//
// Work: the walks share one cell budget for each preview. The sheet index of a part that no one
// indexed before is a cold build of the engine's shared cache (`sheetIndex`), counted on its own
// in `coldIndexCells`: the grid builds the same index when it shows the sheet. The answers of
// complete walks are kept in bounded caches with weak keys (`pivot-memo.ts`).

import type { Element, XmlPart } from '../package/tree.ts';
import { attr, child, elements, textOf } from '../package/query.ts';
import { NS } from '../package/namespaces.ts';
import { MAX_COLS } from '../cell-ref.ts';
import {
  cellKey,
  sheetIndex,
  sheetIndexTestRecorder,
  type CellEntry,
  type SheetIndex,
} from '../workbook/sheet-index.ts';
import { holdsContent, type RangeBox } from '../store/clear-range.ts';
import { cellOrNestedHasFormula, partHasFormula } from '../store/calc.ts';
import { a1Box, xsUnsignedInt } from './pivot-lexical.ts';
import { BoundedWeakCache } from './pivot-memo.ts';
import { countPivotWork } from './pivot-work.ts';
// Defined as `true` in the package build, so each work probe below is dead code there
// (`pivot-work.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/**
 * The cells that one preview may visit, shared by every walk of that preview. A walk that
 * reaches the end of the budget stops, and its caller treats the result as incomplete.
 */
export interface CellBudget {
  left: number;
}

const evicted = () => {
  if (typeof __XLSX_SHIPPING__ === 'undefined') countPivotWork('cacheEvictions');
};

/** The most boxes that one part keeps answers for. More boxes are walked each time. */
const MAX_BOXES = 1_024;

/** The sheet index of `part`, with the cells of a cold build counted in `coldIndexCells`. */
function indexOf(part: XmlPart): SheetIndex {
  // The guard has the form of every other call site, so the shipped build drops the block and,
  // with it, the only references to the recorders.
  if (typeof __XLSX_SHIPPING__ === 'undefined') {
    const recorder = sheetIndexTestRecorder();
    const before = recorder.cells;
    const index = sheetIndex(part);
    countPivotWork('coldIndexCells', recorder.cells - before);
    return index;
  }
  return sheetIndex(part);
}

/**
 * Whether the sheet index of `part` records a problem: a row out of order or repeated, a wrapped
 * row or cell, or a cell out of place. The index skips such content, so a walk over it is not
 * certain.
 */
export function sheetIndexProblems(part: XmlPart): boolean {
  return indexOf(part).problems.length > 0;
}

/** The first position of `order` whose cell is on row `row` or after it. */
function firstAtRow(order: readonly number[], row: number): number {
  // The index keeps rows in ascending order, so the row of each key never decreases, also when
  // the cells of one row are out of order.
  let lo = 0;
  let hi = order.length;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (Math.floor(order[mid]! / MAX_COLS) < row) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

/**
 * Calls `visit` for each indexed cell inside `box` that `keep` accepts (by default, each cell
 * that the change check reads, `storedIn`). Every indexed cell of the rows of `box` costs one
 * unit of `budget`, also one outside its columns. False when the budget ends before the walk does.
 */
function eachStored(
  index: SheetIndex,
  box: RangeBox,
  budget: CellBudget,
  visit: (cell: CellEntry) => void,
  keep: (cell: Element) => boolean = storedIn
): boolean {
  const [top, left, bottom, right] = box;
  for (let i = firstAtRow(index.order, top); i < index.order.length; i += 1) {
    const key = index.order[i]!;
    if (Math.floor(key / MAX_COLS) > bottom) break;
    if (budget.left <= 0) return false;
    budget.left -= 1;
    const cell = index.cells.get(key)!;
    if (cell.col < left || cell.col > right || !keep(cell.el)) continue;
    visit(cell);
  }
  return true;
}

/**
 * Whether the change check reads a cell: `holdsContent`, or a child element in another
 * namespace, which can wrap a value or a formula (`mc:AlternateContent`). An unknown counts.
 */
const storedIn = (cell: Element) =>
  holdsContent(cell) || elements(cell).some((el) => el.ns !== NS.x);

/** The deepest markup compatibility content that `wrapsResult` reads. Deeper content counts. */
const MAX_WRAP_DEPTH = 32;

const isResult = (el: Element) =>
  el.ns === NS.x && (el.local === 'v' || el.local === 'is' || el.local === 'f');

/**
 * Whether `el`, a child of a cell in another namespace, holds an `x:v`, `x:is`, or `x:f` at any
 * depth: a stored result that core cannot resolve (Part 3, 9.2 and 9.3). Content deeper than
 * `MAX_WRAP_DEPTH` counts as one. Each element of the cell is read at most once.
 */
function wrapsResult(el: Element, depth: number): boolean {
  if (depth > MAX_WRAP_DEPTH) return true;
  for (const c of elements(el)) if (isResult(c) || wrapsResult(c, depth + 1)) return true;
  return false;
}

/** What a cell stores as report output: a result as a child, a wrapped one, or none. */
type StoredKind = 'result' | 'wrapped' | 'none';

function storedKind(cell: Element): StoredKind {
  const content = elements(cell);
  if (content.some(isResult)) return 'result';
  return content.some((el) => el.ns !== NS.x && wrapsResult(el, 1)) ? 'wrapped' : 'none';
}

const boxKey = (box: RangeBox) => box.join(',');

/** A small map of answers by box, kept for one part. */
function remember<V>(
  cache: BoundedWeakCache<XmlPart, Map<string, V>>,
  part: XmlPart,
  key: string,
  value: V
) {
  let byBox = cache.get(part);
  if (!byBox) cache.set(part, (byBox = new Map()));
  if (byBox.size < MAX_BOXES) byBox.set(key, value);
}

/** The stored output of a box: the cells with a result, and the cells with a wrapped one. */
export interface StoredCells {
  readonly count: number;
  readonly wrapped: number;
  readonly complete: boolean;
}

/** The complete stored counts of each worksheet part, by box: at most 256 parts. */
const storedCounts = new BoundedWeakCache<XmlPart, Map<string, StoredCells>>(256, 256, evicted);

/**
 * The number of stored cells inside `box`, and whether the walk read every row of it before the
 * budget ended. Counts the visited cells in `outputCellsRead`. A part and box that a complete
 * walk read before cost nothing, so a revision that keeps the report sheet reads no output.
 */
export function storedCellsIn(part: XmlPart, box: RangeBox, budget: CellBudget): StoredCells {
  const key = boxKey(box);
  const hit = storedCounts.get(part)?.get(key);
  if (hit !== undefined) return hit;
  let count = 0;
  let wrapped = 0;
  const start = budget.left;
  const complete = eachStored(
    indexOf(part),
    box,
    budget,
    () => {},
    (el) => {
      const kind = storedKind(el);
      if (kind === 'result') count += 1;
      else if (kind === 'wrapped') wrapped += 1;
      return false;
    }
  );
  if (typeof __XLSX_SHIPPING__ === 'undefined')
    countPivotWork('outputCellsRead', start - budget.left);
  const result = Object.freeze({ count, wrapped, complete });
  if (complete) remember(storedCounts, part, key, result);
  return result;
}

/** Whether each worksheet part holds a formula cell inside a box: at most 256 parts. */
const formulaBoxes = new BoundedWeakCache<XmlPart, Map<string, boolean>>(256, 256, evicted);

/** The most formula ranges that one part keeps. A part with more counts as meeting every range. */
const MAX_FORMULA_RANGES = 10_000;

/** The ranges of the formulas of one part, or `everywhere` when one cannot be read whole. */
type FormulaRanges = readonly RangeBox[] | 'everywhere';

const formulaRanges = new BoundedWeakCache<XmlPart, FormulaRanges>(256, 64 * 1024, evicted);

/**
 * The `x:f/@ref` ranges of the formula cells of `part`. Visits every indexed cell of a part that
 * holds a formula, once for each part object, and counts the visits in `comparedCells`. A walk
 * that the budget stops gives undefined: an unknown, which the caller counts as a formula.
 */
function rangesOf(part: XmlPart, budget: CellBudget): FormulaRanges | undefined {
  const hit = formulaRanges.get(part);
  if (hit) return hit;
  if (!partHasFormula(part)) return [];
  const index = indexOf(part);
  // A row inside a wrapper can hold a master that the index does not see.
  let found: FormulaRanges = index.problems.length > 0 ? 'everywhere' : [];
  const start = budget.left;
  let complete = true;
  for (const key of index.order) {
    if (found === 'everywhere') break;
    if (budget.left <= 0) {
      complete = false;
      break;
    }
    budget.left -= 1;
    const el = index.cells.get(key)!.el;
    const f = child(el, 'x:f');
    if (!f) {
      if (cellOrNestedHasFormula(el)) found = 'everywhere';
      continue;
    }
    const ref = attr(f, 'ref');
    if (ref === undefined) continue;
    const range = a1Box(ref);
    if (!range || found.length >= MAX_FORMULA_RANGES) found = 'everywhere';
    else (found as RangeBox[]).push(range);
  }
  if (typeof __XLSX_SHIPPING__ === 'undefined')
    countPivotWork('comparedCells', start - budget.left);
  if (!complete) return undefined;
  formulaRanges.set(part, found, found === 'everywhere' ? 1 : found.length + 1);
  return found;
}

const meets = (a: RangeBox, b: RangeBox) =>
  a[0] <= b[2] && b[0] <= a[2] && a[1] <= b[3] && b[1] <= a[3];

/** The box that holds every range of a formula range list, built once for each list. */
const rangeBounds = new WeakMap<readonly RangeBox[], RangeBox>();

function boundsOf(list: readonly RangeBox[]): RangeBox {
  let bounds = rangeBounds.get(list);
  if (!bounds) {
    let [top, left, bottom, right] = list[0]!;
    for (const [t, l, b, r] of list) {
      top = Math.min(top, t);
      left = Math.min(left, l);
      bottom = Math.max(bottom, b);
      right = Math.max(right, r);
    }
    rangeBounds.set(list, (bounds = [top, left, bottom, right]));
  }
  return bounds;
}

/**
 * Whether `box` can hold the result of a formula: a formula cell in it
 * (`cellOrNestedHasFormula`), a formula range of the sheet that meets it (`rangesOf`), or an
 * unknown, such as a walk that the budget stopped. Counts the visited cells in `comparedCells`.
 */
export function formulaIn(part: XmlPart, box: RangeBox, budget: CellBudget): boolean {
  const key = boxKey(box);
  const hit = formulaBoxes.get(part)?.get(key);
  if (hit !== undefined) return hit;
  const ranges = rangesOf(part, budget);
  if (ranges === undefined) return true;
  // Each formula range that the box is compared with costs one unit of the shared budget, so many
  // source boxes on a sheet with many formula ranges cannot do unbounded work. A comparison that
  // the budget stops is an unknown, which counts as a formula and is not kept.
  let meetsRange = ranges === 'everywhere';
  // A box outside the bounds of all the ranges meets none of them, and costs no comparison.
  if (!meetsRange && ranges.length > 0 && meets(boundsOf(ranges as readonly RangeBox[]), box)) {
    const list = ranges as readonly RangeBox[];
    const start = budget.left;
    let i = 0;
    for (; i < list.length && !meetsRange; i += 1) {
      if (budget.left <= 0) break;
      budget.left -= 1;
      meetsRange = meets(list[i]!, box);
    }
    if (typeof __XLSX_SHIPPING__ === 'undefined')
      countPivotWork('rangeComparisons', start - budget.left);
    if (!meetsRange && i < list.length) return true;
  }
  if (meetsRange) {
    remember(formulaBoxes, part, key, true);
    return true;
  }
  let found = false;
  const start = budget.left;
  const complete = eachStored(indexOf(part), box, budget, (cell) => {
    if (!found && cellOrNestedHasFormula(cell.el)) found = true;
  });
  if (typeof __XLSX_SHIPPING__ === 'undefined')
    countPivotWork('comparedCells', start - budget.left);
  if (complete) remember(formulaBoxes, part, key, found);
  return found || !complete;
}

/** The deepest element tree that the comparison reads. A deeper one counts as changed. */
const MAX_COMPARE_DEPTH = 32;

function sameTree(a: Element | undefined, b: Element | undefined, depth: number): boolean {
  if (a === b) return true;
  if (!a || !b || depth > MAX_COMPARE_DEPTH) return false;
  if (a.ns !== b.ns || a.local !== b.local || a.attrs.length !== b.attrs.length) return false;
  for (let i = 0; i < a.attrs.length; i += 1) {
    const x = a.attrs[i]!;
    const y = b.attrs[i]!;
    if (x.ns !== y.ns || x.local !== y.local || x.value !== y.value) return false;
  }
  if (a.children.length !== b.children.length) return false;
  for (let i = 0; i < a.children.length; i += 1) {
    const x = a.children[i]!;
    const y = b.children[i]!;
    if (x.type !== y.type) return false;
    if (x.type === 'text') {
      if (x.value !== (y as typeof x).value) return false;
    } else if (!sameTree(x, y as Element, depth + 1)) return false;
  }
  return true;
}

/** The shared string items of the two revisions that a comparison reads. */
export interface StringTables {
  readonly before: readonly Element[];
  readonly after: readonly Element[];
}

/** The `x:si` item that the `x:v` of a shared string cell names in `items`, or undefined. */
function sharedItem(cell: Element, items: readonly Element[]): Element | undefined {
  const v = child(cell, 'x:v');
  const i = v ? xsUnsignedInt(textOf(v)) : undefined;
  return i === undefined ? undefined : items[i];
}

function sameContent(a: Element, b: Element, strings: StringTables): boolean {
  if (a === b && strings.before === strings.after) return true;
  const t = attr(a, 't');
  if (t !== attr(b, 't')) return false;
  const xs = elements(a);
  const ys = elements(b);
  if (xs.length !== ys.length) return false;
  const sameTables = strings.before === strings.after;
  for (let i = 0; i < xs.length; i += 1) {
    const x = xs[i]!;
    const y = ys[i]!;
    if (t === 's' && x.ns === NS.x && x.local === 'v' && y.ns === NS.x && y.local === 'v') {
      // The index names an item of each revision's own table: compare the items. An index that
      // names no item is an unknown, so it counts as a change.
      const p = sharedItem(a, strings.before);
      const q = sharedItem(b, strings.after);
      if (!p || !q || !sameTree(p, q, 0)) return false;
      continue;
    }
    // A wrapped shared string index cannot be read through two other tables.
    if (t === 's' && !sameTables && (x.ns !== NS.x || y.ns !== NS.x)) return false;
    if (!sameTree(x, y, 0)) return false;
  }
  return true;
}

/**
 * The answers of complete comparisons, by the new part: one old part for each, at most 256 new
 * parts. A comparison against another old part replaces the entry.
 */
const comparisons = new BoundedWeakCache<
  XmlPart,
  {
    readonly before: WeakRef<XmlPart>;
    /** The shared string items of each revision: the same array for the same table part. */
    readonly beforeItems: WeakRef<readonly Element[]>;
    readonly afterItems: WeakRef<readonly Element[]>;
    readonly byBox: Map<string, boolean>;
  }
>(256, 256, evicted);

/**
 * Whether the stored content inside `box` differs between two revisions of one worksheet. The
 * same part object costs nothing. Otherwise the walk visits the cells of the rows of the box in
 * both revisions, and counts them in `comparedCells`. A walk that the budget stops counts as a
 * change: an uncertain comparison invalidates (design, "Standalone and connected saves").
 */
export function rangeChanged(
  before: XmlPart,
  after: XmlPart,
  box: RangeBox,
  budget: CellBudget,
  strings: StringTables
): boolean {
  if (before === after && strings.before === strings.after) return false;
  const key = boxKey(box);
  let entry = comparisons.get(after);
  if (
    entry &&
    (entry.before.deref() !== before ||
      entry.beforeItems.deref() !== strings.before ||
      entry.afterItems.deref() !== strings.after)
  )
    entry = undefined;
  const hit = entry?.byBox.get(key);
  if (hit !== undefined) return hit;
  const was = indexOf(before);
  const start = budget.left;
  let changed = false;
  let count = 0;
  let complete = eachStored(indexOf(after), box, budget, (cell) => {
    count += 1;
    if (changed) return;
    const old = was.cells.get(cellKey(cell.row, cell.col));
    if (!old || !storedIn(old.el) || !sameContent(old.el, cell.el, strings)) changed = true;
  });
  // A stored cell that the edit removed is in the old revision only.
  if (complete && !changed)
    complete = eachStored(was, box, budget, () => {
      count -= 1;
    });
  if (typeof __XLSX_SHIPPING__ === 'undefined')
    countPivotWork('comparedCells', start - budget.left);
  const result = changed || !complete || count !== 0;
  // An incomplete walk depends on the budget, so only a complete answer is kept.
  if (complete || changed) {
    if (!entry)
      comparisons.set(
        after,
        (entry = {
          before: new WeakRef(before),
          beforeItems: new WeakRef(strings.before),
          afterItems: new WeakRef(strings.after),
          byBox: new Map(),
        })
      );
    if (entry.byBox.size < MAX_BOXES) entry.byBox.set(key, result);
  }
  return result;
}
