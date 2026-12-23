// The persistent row structure of the sheet index (change `workbook-action-performance`, task
// 2.2): a radix tree over the 0-based row number with 32 slots on each of four levels, which
// covers the 1,048,576 rows of a worksheet (`MAX_ROWS`). A leaf slot holds the record of one
// indexed `x:row`. Each node keeps a summary of its subtree: the rows, cells, formula cells (with
// a separate count of those with no stored result) and cells with a value, and the last row and
// column that hold a value, and the hidden rows.
//
// A change copies the four nodes on the path from the root to the row, and shares every other
// node with the previous revision. So a changed row costs at most 4 nodes of 32 slots, and the
// summary of the sheet, with its bounds after a removal or a shrink, comes from the summaries of
// at most 32 slots on each level. The structure holds the rows that exist, never the rows that
// a reference names. Nodes are immutable after they are built; no node refers to an older
// revision.

import type { Element } from '../package/tree.ts';
import { attr } from '../package/query.ts';
import { MAX_ROWS } from '../cell-ref.ts';
import { countWork } from '../work-probe.ts';
// Defined as `true` in the package build, so each work probe below is dead code there
// (`work-probe.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/** One cell of the index. */
export interface CellEntry {
  /** 0-based row. */
  readonly row: number;
  /** 0-based column. */
  readonly col: number;
  readonly el: Element;
  /** The row element that holds the cell. */
  readonly rowEl: Element;
}

/** The summary of a subtree, or of one row. */
interface Summary {
  readonly rows: number;
  readonly cellCount: number;
  readonly formulas: number;
  /** Formula cells with no stored result: an `x:f` and no `x:v`. */
  readonly unresolved: number;
  /** Cells with a child element: a value, a formula or inline text. */
  readonly valued: number;
  /** The last 0-based row and column with a valued cell, or -1. */
  readonly lastValueRow: number;
  readonly lastValueCol: number;
  /** Rows with `x:row/@hidden` (`CT_Row`, ECMA-376 Part 1, 18.3.1.73). */
  readonly hidden: number;
}

/** The record of one indexed `x:row`. */
export interface RowRecord extends Summary {
  readonly leaf: true;
  /** 0-based row. */
  readonly row: number;
  readonly el: Element;
  /** The indexed cells in document order. */
  readonly cells: readonly CellEntry[];
  /** The columns of the indexed cells, ascending. */
  readonly cols: Int32Array;
  /** The cells in the order of `cols`. The same array as `cells` when they are in order. */
  readonly byCol: readonly CellEntry[];
  /** The columns of the valued cells, ascending. */
  readonly valueCols: Int32Array;
}

/** One node of the tree. */
export interface RowNode extends Summary {
  readonly leaf: false;
  readonly kids: readonly (RowNode | RowRecord | undefined)[];
}

const BITS = 5;
const MASK = 31;
/** The level of the root: levels 3 to 0 hold bits 19 to 0 of the row. */
const TOP = 3;

/** The first position in `list` whose value is at least `v`. */
export function lowerBoundInt(list: Int32Array, v: number): number {
  let lo = 0;
  let hi = list.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (list[mid]! < v) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

/** Whether a cell element holds a child element: a value, a formula or inline text. */
export const isValued = (el: Element): boolean => el.children.some((n) => n.type === 'element');

/** Whether `x:row/@hidden` (an `xsd:boolean`) is true. */
const isHiddenRow = (el: Element): boolean => {
  const flag = attr(el, 'hidden')?.trim();
  return flag === '1' || flag === 'true';
};

/** The record of a row, from its cells in document order. */
export function rowRecord(
  row: number,
  el: Element,
  cells: readonly CellEntry[],
  formulas: number,
  inOrder: boolean,
  unresolved = 0
): RowRecord {
  const byCol = inOrder ? cells : cells.slice().sort((a, b) => a.col - b.col);
  const cols = new Int32Array(byCol.length);
  let valued = 0;
  for (let i = 0; i < byCol.length; i += 1) {
    cols[i] = byCol[i]!.col;
    if (isValued(byCol[i]!.el)) valued += 1;
  }
  const valueCols = new Int32Array(valued);
  for (let i = 0, k = 0; i < byCol.length; i += 1)
    if (isValued(byCol[i]!.el)) valueCols[k++] = byCol[i]!.col;
  return {
    leaf: true,
    row,
    el,
    cells,
    cols,
    byCol,
    valueCols,
    rows: 1,
    cellCount: cells.length,
    formulas,
    unresolved,
    valued,
    lastValueRow: valued > 0 ? row : -1,
    lastValueCol: valued > 0 ? valueCols[valued - 1]! : -1,
    hidden: isHiddenRow(el) ? 1 : 0,
  };
}

/** The node over `kids`, with its summary, or undefined when it holds no row. */
function node(kids: (RowNode | RowRecord | undefined)[]): RowNode | undefined {
  let rows = 0;
  let cellCount = 0;
  let formulas = 0;
  let unresolved = 0;
  let valued = 0;
  let lastValueRow = -1;
  let lastValueCol = -1;
  let hidden = 0;
  while (kids.length > 0 && kids[kids.length - 1] === undefined) kids.pop();
  for (const k of kids) {
    if (!k) continue;
    rows += k.rows;
    cellCount += k.cellCount;
    formulas += k.formulas;
    unresolved += k.unresolved;
    valued += k.valued;
    hidden += k.hidden;
    if (k.lastValueRow > lastValueRow) lastValueRow = k.lastValueRow;
    if (k.lastValueCol > lastValueCol) lastValueCol = k.lastValueCol;
  }
  if (rows === 0) return undefined;
  return {
    leaf: false,
    kids,
    rows,
    cellCount,
    formulas,
    unresolved,
    valued,
    lastValueRow,
    lastValueCol,
    hidden,
  };
}

/** The record of `row`, or undefined. */
export function recordAt(root: RowNode | undefined, row: number): RowRecord | undefined {
  if (!root || !Number.isInteger(row) || row < 0 || row >= MAX_ROWS) return undefined;
  let n: RowNode | RowRecord | undefined = root;
  for (let level = TOP; level >= 0; level -= 1) {
    if (!n || n.leaf) return undefined;
    n = n.kids[(row >> (level * BITS)) & MASK];
  }
  return n && n.leaf ? n : undefined;
}

/** The tree with `record` at `row`, or with no record there when it is undefined. */
export function withRecord(
  root: RowNode | undefined,
  row: number,
  record: RowRecord | undefined
): RowNode | undefined {
  const put = (n: RowNode | undefined, level: number): RowNode | undefined => {
    const i = (row >> (level * BITS)) & MASK;
    const old = n?.kids[i];
    const next = level === 0 ? record : put(old as RowNode | undefined, level - 1);
    if (next === old) return n;
    const kids = n ? n.kids.slice() : [];
    if (typeof __XLSX_SHIPPING__ === 'undefined') {
      countWork('sheetIndexNodesCopied');
      countWork('sheetIndexSlotsCopied', kids.length);
    }
    while (kids.length <= i) kids.push(undefined);
    kids[i] = next;
    return node(kids);
  };
  return put(root, TOP);
}

/** The tree of `records`, ascending by row, built bottom up with no copy of a node. */
export function treeOf(records: readonly RowRecord[]): RowNode | undefined {
  let level: (RowNode | RowRecord)[] = records.slice();
  for (let l = 0; l <= TOP; l += 1) {
    const shift = (l + 1) * BITS;
    const up: RowNode[] = [];
    let kids: (RowNode | RowRecord | undefined)[] = [];
    let group = -1;
    const flush = () => {
      const n = kids.length > 0 ? node(kids) : undefined;
      if (n) up.push(n);
    };
    for (const k of level) {
      const row = firstRow(k);
      const g = row >> shift;
      if (g !== group) {
        flush();
        kids = [];
        group = g;
      }
      const i = (row >> (l * BITS)) & MASK;
      while (kids.length < i) kids.push(undefined);
      kids[i] = k;
    }
    flush();
    level = up;
  }
  return level[0] as RowNode | undefined;
}

/** The first row under a slot. */
function firstRow(k: RowNode | RowRecord): number {
  let n: RowNode | RowRecord = k;
  while (!n.leaf) n = n.kids.find((x) => x !== undefined)!;
  return n.row;
}

/** The record with the greatest row below `row`, or undefined. */
export function recordBefore(root: RowNode | undefined, row: number): RowRecord | undefined {
  const find = (n: RowNode, level: number, bound: number): RowRecord | undefined => {
    const at = bound >= MAX_ROWS ? MASK : (bound >> (level * BITS)) & MASK;
    for (let i = Math.min(at, n.kids.length - 1); i >= 0; i -= 1) {
      const k = n.kids[i];
      if (!k) continue;
      // Below the slot of `bound`, every row of a slot is below it.
      const inner = i === at ? bound : MAX_ROWS;
      if (k.leaf) {
        if (k.row < bound) return k;
        continue;
      }
      const found = find(k, level - 1, inner);
      if (found) return found;
    }
    return undefined;
  };
  return root && row > 0 ? find(root, TOP, Math.min(row, MAX_ROWS)) : undefined;
}

/** The record with the least row above `row`, or undefined. */
export function recordAfter(root: RowNode | undefined, row: number): RowRecord | undefined {
  const find = (n: RowNode, level: number, bound: number): RowRecord | undefined => {
    const at = bound < 0 ? 0 : (bound >> (level * BITS)) & MASK;
    for (let i = at; i < n.kids.length; i += 1) {
      const k = n.kids[i];
      if (!k) continue;
      const inner = i === at ? bound : -1;
      if (k.leaf) {
        if (k.row > bound) return k;
        continue;
      }
      const found = find(k, level - 1, inner);
      if (found) return found;
    }
    return undefined;
  };
  return root && row < MAX_ROWS - 1 ? find(root, TOP, Math.max(row, -1)) : undefined;
}

/**
 * The records from row `first` to row `last`, ascending. It skips each subtree outside the rows,
 * so the cost is the records in the rows and the paths to them, never the rows that the bounds
 * name. With `cellsOnly`, it also skips each subtree and record that holds no cell (a row kept
 * for its height or its format only), so the cost is the rows that hold cells.
 */
export function* recordsBetween(
  root: RowNode | undefined,
  first: number,
  last: number,
  cellsOnly = false
): Generator<RowRecord, void, undefined> {
  function* walk(n: RowNode, level: number, base: number): Generator<RowRecord, void, undefined> {
    const span = 1 << (level * BITS);
    for (let i = 0; i < n.kids.length; i += 1) {
      const k = n.kids[i];
      const start = base + i * span;
      if (!k || start + span - 1 < first) continue;
      if (start > last) return;
      if (cellsOnly && k.cellCount === 0) continue;
      if (k.leaf) yield k;
      else yield* walk(k, level - 1, start);
    }
  }
  if (root && first <= last) yield* walk(root, TOP, 0);
}

/**
 * The number of hidden rows from row `first` to row `last`. A subtree inside the rows gives its
 * summary, so the cost is the two paths to the ends, never the rows between them.
 */
export function hiddenBetween(root: RowNode | undefined, first: number, last: number): number {
  const count = (n: RowNode, level: number, base: number): number => {
    const span = 1 << (level * BITS);
    let sum = 0;
    for (let i = 0; i < n.kids.length; i += 1) {
      const k = n.kids[i];
      const start = base + i * span;
      if (!k || k.hidden === 0 || start + span - 1 < first) continue;
      if (start > last) break;
      if (k.leaf || (start >= first && start + span - 1 <= last)) sum += k.hidden;
      else sum += count(k, level - 1, start);
    }
    return sum;
  };
  return root && root.hidden > 0 && first <= last ? count(root, TOP, 0) : 0;
}

/**
 * The summary count that a walk needs to be nonzero: `cellCount` skips the rows that hold no
 * cell (a row kept for its height or its format only), and `valued` also skips the rows whose
 * cells hold no value, formula or inline text. A walk then costs the rows that it needs.
 */
export type RecordNeed = 'cellCount' | 'valued';

/** Calls `fn` for each record, ascending by row; with `need`, only where that count is nonzero. */
export function forEachRecord(
  root: RowNode | undefined,
  fn: (r: RowRecord) => void,
  need?: RecordNeed
): void {
  const walk = (n: RowNode | RowRecord | undefined) => {
    if (!n || (need !== undefined && n[need] === 0)) return;
    if (n.leaf) fn(n);
    else for (const k of n.kids) walk(k);
  };
  walk(root);
}

/** The records, ascending by row; with `need`, only where that count is nonzero. */
export function* records(
  root: RowNode | undefined,
  need?: RecordNeed
): Generator<RowRecord, void, undefined> {
  if (!root || (need !== undefined && root[need] === 0)) return;
  for (const k of root.kids) {
    if (!k || (need !== undefined && k[need] === 0)) continue;
    if (k.leaf) yield k;
    else yield* records(k, need);
  }
}
