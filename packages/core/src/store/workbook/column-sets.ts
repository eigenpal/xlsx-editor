// The valued rows of each column of a worksheet, for the data edge of a keyboard move
// (`editor/sheet-facts.ts`), as persistent sets (change `workbook-action-performance`, task 2.2).
//
// A set of rows is a radix tree of 32-bit words: three levels of 32 slots over the 1,048,576
// rows of a worksheet (`MAX_ROWS`), and one bit for each row. The sets are in a radix tree over
// the 16,384 columns (`MAX_COLS`): three levels of 32 slots. A changed row updates the sets of
// the columns whose valued cell it adds or removes, and each update copies at most six nodes. A
// lookup, and the next or previous member from a row, read at most 32 slots on each level. The
// sets hold the cells that exist, never a range that the file names. Nodes are immutable after
// they are built, and no node refers to an older revision.

import { MAX_COLS, MAX_ROWS } from '../cell-ref.ts';
import { countWork } from '../work-probe.ts';
import { forEachRecord, recordAt, type RowNode } from './row-trie.ts';
import type { RowChange } from './row-delta.ts';
// Defined as `true` in the package build, so each work probe below is dead code there
// (`work-probe.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

const BITS = 5;
const MASK = 31;

/** A node of a set of rows. On level 1 a slot is a word of 32 rows. */
interface SetNode {
  readonly kids: readonly (SetNode | number | undefined)[];
  /** The rows in the set. */
  readonly size: number;
}

/** A set of 0-based rows. */
export type RowSet = SetNode | undefined;

/** A node of the column tree. On level 0 a slot is the set of one column. */
interface ColumnNode {
  readonly kids: readonly (ColumnNode | SetNode | undefined)[];
}

/** The valued rows of each column. */
export interface ColumnSets {
  readonly root: ColumnNode | undefined;
}

/** The levels of a set: bits 19 to 15, 14 to 10 and 9 to 5; bits 4 to 0 index a word. */
const SET_TOP = 3;
/** The levels of the column tree: bits 14 to 10, 9 to 5 and 4 to 0. */
const COLUMN_TOP = 2;

function bitCount(word: number): number {
  let v = word >>> 0;
  v -= (v >>> 1) & 0x55555555;
  v = (v & 0x33333333) + ((v >>> 2) & 0x33333333);
  return (((v + (v >>> 4)) & 0x0f0f0f0f) * 0x01010101) >>> 24;
}

const sizeOf = (k: SetNode | number | undefined): number =>
  k === undefined ? 0 : typeof k === 'number' ? bitCount(k) : k.size;

function trimmed<T>(kids: (T | undefined)[]): (T | undefined)[] {
  while (kids.length > 0 && kids[kids.length - 1] === undefined) kids.pop();
  return kids;
}

/** Whether `row` is in `set`. */
export function setHas(set: RowSet, row: number): boolean {
  if (!set || !Number.isInteger(row) || row < 0 || row >= MAX_ROWS) return false;
  let n: SetNode | number | undefined = set;
  for (let level = SET_TOP; level >= 1; level -= 1) {
    if (n === undefined || typeof n === 'number') return false;
    n = n.kids[(row >> (level * BITS)) & MASK];
  }
  return typeof n === 'number' && ((n >>> (row & MASK)) & 1) === 1;
}

/** The number of rows in `set`. */
export const setSize = (set: RowSet): number => set?.size ?? 0;

/** `set` with `row` added (`on`) or removed. Copies at most three nodes. */
export function setWith(set: RowSet, row: number, on: boolean): RowSet {
  const put = (n: SetNode | undefined, level: number): SetNode | undefined => {
    const i = (row >> (level * BITS)) & MASK;
    const old = n?.kids[i];
    let next: SetNode | number | undefined;
    if (level === 1) {
      const word = (old as number | undefined) ?? 0;
      const bit = 1 << (row & MASK);
      const changed = on ? word | bit : word & ~bit;
      if (changed === word) return n;
      next = changed === 0 ? undefined : changed;
    } else {
      next = put(old as SetNode | undefined, level - 1);
      if (next === old) return n;
    }
    const kids = n ? n.kids.slice() : [];
    while (kids.length <= i) kids.push(undefined);
    kids[i] = next;
    const size = (n?.size ?? 0) - sizeOf(old) + sizeOf(next);
    return size === 0 ? undefined : { kids: trimmed(kids), size };
  };
  return put(set, SET_TOP);
}

/** The least row of `set` at or after `row`, or undefined. */
export function setNext(set: RowSet, row: number): number | undefined {
  const find = (n: SetNode, level: number, from: number): number | undefined => {
    const shift = level * BITS;
    const base = from - (from & ((1 << (shift + BITS)) - 1));
    for (let i = (from >> shift) & MASK; i < n.kids.length; i += 1) {
      const k = n.kids[i];
      if (k === undefined) continue;
      const start = base + i * (1 << shift);
      const at = Math.max(from, start);
      if (typeof k === 'number') {
        const rest = k >>> (at - start);
        if (rest !== 0) return at + 31 - Math.clz32(rest & -rest);
        continue;
      }
      const found = find(k, level - 1, at);
      if (found !== undefined) return found;
    }
    return undefined;
  };
  // The bound applies to the row after rounding: 1048575.5 rounds up to `MAX_ROWS`, which no
  // set holds. A row that is not a number finds nothing.
  const from = Math.max(0, Math.ceil(row));
  if (!set || !(from < MAX_ROWS)) return undefined;
  return find(set, SET_TOP, from);
}

/** The greatest row of `set` at or before `row`, or undefined. */
export function setPrev(set: RowSet, row: number): number | undefined {
  const find = (n: SetNode, level: number, from: number): number | undefined => {
    const shift = level * BITS;
    const base = from - (from & ((1 << (shift + BITS)) - 1));
    for (let i = Math.min((from >> shift) & MASK, n.kids.length - 1); i >= 0; i -= 1) {
      const k = n.kids[i];
      if (k === undefined) continue;
      const start = base + i * (1 << shift);
      const at = Math.min(from, start + (1 << shift) - 1);
      if (typeof k === 'number') {
        const b = at - start;
        const low = b === 31 ? k : k & ((1 << (b + 1)) - 1);
        if (low !== 0) return start + 31 - Math.clz32(low);
        continue;
      }
      const found = find(k, level - 1, at);
      if (found !== undefined) return found;
    }
    return undefined;
  };
  const from = Math.min(MAX_ROWS - 1, Math.floor(row));
  if (!set || !(from >= 0)) return undefined;
  return find(set, SET_TOP, from);
}

/** The set of `col`, or undefined. */
export function columnRows(sets: ColumnSets, col: number): RowSet {
  if (!Number.isInteger(col) || col < 0 || col >= MAX_COLS) return undefined;
  let n: ColumnNode | SetNode | undefined = sets.root;
  for (let level = COLUMN_TOP; level >= 0; level -= 1) {
    if (!n) return undefined;
    n = (n as ColumnNode).kids[(col >> (level * BITS)) & MASK];
  }
  return n as SetNode | undefined;
}

/** The column tree with `set` for `col`. Copies at most three nodes. */
function withColumn(
  root: ColumnNode | undefined,
  col: number,
  set: RowSet
): ColumnNode | undefined {
  const put = (n: ColumnNode | undefined, level: number): ColumnNode | undefined => {
    const i = (col >> (level * BITS)) & MASK;
    const old = n?.kids[i];
    const next = level === 0 ? set : put(old as ColumnNode | undefined, level - 1);
    if (next === old) return n;
    const kids = n ? n.kids.slice() : [];
    while (kids.length <= i) kids.push(undefined);
    kids[i] = next;
    const out = trimmed(kids);
    return out.length === 0 ? undefined : { kids: out };
  };
  return put(root, COLUMN_TOP);
}

interface Building {
  kids: (Building | number | undefined)[];
  size: number;
}

/** Adds `row` to a set that this build made and no other code has seen. */
function addTo(set: Building, row: number): void {
  let n = set;
  n.size += 1;
  for (let level = SET_TOP; level >= 2; level -= 1) {
    const i = (row >> (level * BITS)) & MASK;
    while (n.kids.length <= i) n.kids.push(undefined);
    let next = n.kids[i] as Building | undefined;
    if (!next) n.kids[i] = next = { kids: [], size: 0 };
    next.size += 1;
    n = next;
  }
  const i = (row >> BITS) & MASK;
  while (n.kids.length <= i) n.kids.push(undefined);
  n.kids[i] = ((n.kids[i] as number | undefined) ?? 0) | (1 << (row & MASK));
}

/** The sets of the valued cells of `tree`, built in full. The cost is in the valued cells. */
export function buildColumnSets(tree: RowNode | undefined): ColumnSets {
  const byColumn = new Map<number, Building>();
  let visits = 0;
  // Only the subtrees with a valued cell: a row that holds no value adds to no set.
  forEachRecord(
    tree,
    (r) => {
      for (const col of r.valueCols) {
        if (typeof __XLSX_SHIPPING__ === 'undefined') visits += 1;
        let set = byColumn.get(col);
        if (!set) byColumn.set(col, (set = { kids: [], size: 0 }));
        addTo(set, r.row);
      }
    },
    'valued'
  );
  let root: ColumnNode | undefined;
  for (const [col, set] of byColumn) root = withColumn(root, col, set);
  if (typeof __XLSX_SHIPPING__ === 'undefined') {
    countWork('columnSetBuilds');
    countWork('columnSetCells', visits);
  }
  return { root };
}

/**
 * The sets after `changes`, from the sets of the previous tree. Each changed row compares its
 * valued columns before and after; the cost is in the cells of the changed rows.
 */
export function columnSetsAfter(
  sets: ColumnSets,
  previous: RowNode | undefined,
  next: RowNode | undefined,
  changes: readonly RowChange[]
): ColumnSets {
  let root = sets.root;
  let visits = 0;
  let updates = 0;
  const update = (col: number, row: number, on: boolean) => {
    if (typeof __XLSX_SHIPPING__ === 'undefined') updates += 1;
    root = withColumn(root, col, setWith(columnRows({ root }, col), row, on));
  };
  for (const c of changes) {
    const row = c.row - 1;
    const old = recordAt(previous, row)?.valueCols ?? new Int32Array(0);
    const now = recordAt(next, row)?.valueCols ?? new Int32Array(0);
    if (typeof __XLSX_SHIPPING__ === 'undefined') visits += old.length + now.length;
    let i = 0;
    let j = 0;
    while (i < old.length || j < now.length) {
      const a = i < old.length ? old[i]! : Infinity;
      const b = j < now.length ? now[j]! : Infinity;
      if (a === b) {
        i += 1;
        j += 1;
      } else if (a < b) {
        update(a, row, false);
        i += 1;
      } else {
        update(b, row, true);
        j += 1;
      }
    }
  }
  if (typeof __XLSX_SHIPPING__ === 'undefined') {
    countWork('columnSetUpdates', updates);
    countWork('columnSetCells', visits);
  }
  return { root };
}
