/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The areas of the formula graph (design D6 of the change `workbook-formulas`, task 5.1):
// the skip index of an interval list, and the hulls of the spans of dynamic references.
// Private to `graph.ts`, whose header gives the rules ("Spans").
//
// The list holds the areas of the cell references of ECMA-376 Part 1, 18.17.2.3, sorted by their
// first row, then by their first column. The index is a balanced binary tree over the list: the
// node of the entries `[lo, hi)` splits them at `mid = (lo + hi) >>> 1`. Each split point
// belongs to one inner node, so the inner node of `mid` has the slot `mid - 1`, and a list of `n`
// entries has `n - 1` inner nodes in four `Int32Array`s, with no other allocation. An inner node
// holds the smallest first row, the largest last row, the smallest first column, and the
// largest last column of its entries. A lookup of a cell skips each node whose aggregate cannot
// hold the cell, so disjoint rows, disjoint columns, and a whole-column entry among them cost
// the nodes on a few paths, not the entries above the cell.
//
// Work (design D6): the caller counts `innerNodes(n)` before `buildAreaIndex` allocates. A
// lookup counts one step before it reads each node that it visits: an inner node, or an entry.
// It visits the entries in the order of the list.
//
// A hull holds the cells that the reference result of a formula node can name: one bounding box
// for each sheet, or any cell of any sheet. Each operation on hulls counts each box that it reads
// before it reads it.
import { MAX_COLS, MAX_ROWS } from '@xlsx-editor.dev/core/store';
import { operandsOf, type FormulaNode } from '../formula/parser';
import type { SheetId } from './source';

/** An area of an interval list, with zero-based rows and columns. */
export interface IndexedArea {
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}

/** The inner nodes of the index of one list, by slot `mid - 1`. */
export interface AreaIndex {
  readonly top: Int32Array;
  readonly bottom: Int32Array;
  readonly left: Int32Array;
  readonly right: Int32Array;
}

/** The inner nodes of the index of a list of `count` entries. */
export const innerNodes = (count: number): number => (count > 1 ? count - 1 : 0);

/** The order of an interval list: first row, then first column. The caller breaks ties. */
export const compareAreas = (a: IndexedArea, b: IndexedArea): number =>
  a.top - b.top || a.left - b.left;

/**
 * The index of a sorted list. The caller counts `innerNodes(areas.length)` first. One pass
 * after the children, with an explicit stack: its depth is at most 2 log2 n frames.
 */
export function buildAreaIndex(areas: readonly IndexedArea[]): AreaIndex {
  const size = innerNodes(areas.length);
  const index: AreaIndex = {
    top: new Int32Array(size),
    bottom: new Int32Array(size),
    left: new Int32Array(size),
    right: new Int32Array(size),
  };
  if (size === 0) return index;
  // The aggregate of a child: an entry, or the inner node of its split point.
  const child = (lo: number, hi: number, out: number[]) => {
    if (hi - lo === 1) {
      const area = areas[lo]!;
      out[0] = area.top;
      out[1] = area.bottom;
      out[2] = area.left;
      out[3] = area.right;
      return;
    }
    const slot = ((lo + hi) >>> 1) - 1;
    out[0] = index.top[slot]!;
    out[1] = index.bottom[slot]!;
    out[2] = index.left[slot]!;
    out[3] = index.right[slot]!;
  };
  const a = [0, 0, 0, 0];
  const b = [0, 0, 0, 0];
  // Frames of three numbers: lo, hi, and 1 once the children are done.
  const stack = [0, areas.length, 0];
  while (stack.length > 0) {
    const ready = stack.pop()!;
    const hi = stack.pop()!;
    const lo = stack.pop()!;
    if (hi - lo < 2) continue;
    const mid = (lo + hi) >>> 1;
    if (ready === 0) {
      stack.push(lo, hi, 1, lo, mid, 0, mid, hi, 0);
      continue;
    }
    child(lo, mid, a);
    child(mid, hi, b);
    const slot = mid - 1;
    index.top[slot] = Math.min(a[0]!, b[0]!);
    index.bottom[slot] = Math.max(a[1]!, b[1]!);
    index.left[slot] = Math.min(a[2]!, b[2]!);
    index.right[slot] = Math.max(a[3]!, b[3]!);
  }
  return index;
}

/**
 * Visit each area of a sorted list that holds the cell, in the order of the list. `step` counts
 * before each node that the lookup reads: an inner node, or an entry of `areas`.
 */
export function visitAreas<T extends IndexedArea>(
  areas: readonly T[],
  index: AreaIndex,
  row: number,
  col: number,
  step: () => void,
  visit: (area: T) => void
): void {
  if (areas.length === 0) return;
  const stack = [0, areas.length];
  while (stack.length > 0) {
    const hi = stack.pop()!;
    const lo = stack.pop()!;
    step();
    if (hi - lo === 1) {
      const area = areas[lo]!;
      if (area.top <= row && area.bottom >= row && area.left <= col && area.right >= col)
        visit(area);
      continue;
    }
    const mid = (lo + hi) >>> 1;
    const slot = mid - 1;
    if (
      index.top[slot]! > row ||
      index.bottom[slot]! < row ||
      index.left[slot]! > col ||
      index.right[slot]! < col
    )
      continue;
    // The right half under the left, so the walk takes the entries in the order of the list.
    stack.push(mid, hi, lo, mid);
  }
}

/** The reference operators of 18.17.2.2. */
export const REFERENCE_OPERATORS: ReadonlySet<string> = new Set(['range', 'intersect', 'union']);

/** A bounding box of cells on one sheet. */
export interface Box {
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}

/** A span of a dynamic reference: a box on one sheet (design D6, "Spans" in `graph.ts`). */
export interface SheetSpan {
  readonly sheet: SheetId;
  readonly box: Box;
}

/**
 * The cells that the reference result of a node can name: one bounding box for each sheet, or,
 * with `any`, any cell of any sheet.
 */
export interface Hull {
  readonly any: boolean;
  readonly boxes: ReadonlyMap<SheetId, Box>;
}

export const NO_CELLS: Hull = { any: false, boxes: new Map() };
export const ANY_CELL: Hull = { any: true, boxes: new Map() };
const WHOLE_SHEET: Box = { top: 0, left: 0, bottom: MAX_ROWS - 1, right: MAX_COLS - 1 };

export const boundingBox = (a: Box, b: Box): Box => ({
  top: Math.min(a.top, b.top),
  left: Math.min(a.left, b.left),
  bottom: Math.max(a.bottom, b.bottom),
  right: Math.max(a.right, b.right),
});

/**
 * The operands of a dynamic node whose cells its reference result can name: both operands of a
 * reference operator, and the arguments of the functions of "Spans" in `graph.ts` that return one of
 * their references. Any other function has none: its result can name any cell.
 */
export function passedOperands(node: FormulaNode): readonly (number | null | undefined)[] {
  if (REFERENCE_OPERATORS.has(node.kind)) return operandsOf(node);
  if (node.kind !== 'call') return [];
  switch (node.name) {
    case 'INDEX':
    case 'OFFSET':
      return [node.args[0]];
    case 'IF':
      return [node.args[1], node.args[2]];
    case 'IFERROR':
      return [node.args[0], node.args[1]];
    case 'CHOOSE':
      return node.args.slice(1);
    default:
      return [];
  }
}

/** Whether a call gives a span of its own, also outside a range (design D5 `dynamic-range`). */
export const spanCall = (node: FormulaNode): boolean =>
  node.kind === 'call' && (node.name === 'OFFSET' || node.name === 'INDIRECT');

/**
 * The operations on hulls of one build. `charge` counts each box that an operation reads
 * against the reference cap, before the operation.
 */
export function hullOperations(charge: (units: number) => void) {
  /** The cells that either hull can name. Each box read counts first. */
  const join = (a: Hull, b: Hull): Hull => {
    if (a.any || b.any) return ANY_CELL;
    charge(a.boxes.size + b.boxes.size);
    const boxes = new Map(a.boxes);
    for (const [sheet, box] of b.boxes) {
      const other = boxes.get(sheet);
      boxes.set(sheet, other ? boundingBox(other, box) : box);
    }
    return { any: false, boxes };
  };

  /** The hull of a reference operator (18.17.2.2) on two hulls. Each box read counts first. */
  const operatorHull = (kind: string, a: Hull, b: Hull): Hull => {
    if (kind === 'union') return join(a, b);
    if (kind === 'intersect') {
      if (a.any) return b;
      if (b.any) return a;
      charge(a.boxes.size + b.boxes.size);
      const boxes = new Map<SheetId, Box>();
      for (const [sheet, x] of a.boxes) {
        const y = b.boxes.get(sheet);
        if (!y) continue;
        const top = Math.max(x.top, y.top);
        const left = Math.max(x.left, y.left);
        const bottom = Math.min(x.bottom, y.bottom);
        const right = Math.min(x.right, y.right);
        if (top <= bottom && left <= right) boxes.set(sheet, { top, left, bottom, right });
      }
      return { any: false, boxes };
    }
    // A range: the bounding box of its two operands on one sheet. An operand that can name any
    // cell can name any cell of the sheet of the other.
    if (a.any && b.any) return ANY_CELL;
    charge(a.boxes.size + b.boxes.size);
    const boxes = new Map<SheetId, Box>();
    for (const [sheet, x] of a.boxes) {
      const y = b.any ? WHOLE_SHEET : b.boxes.get(sheet);
      if (y) boxes.set(sheet, boundingBox(x, y));
    }
    if (a.any) for (const sheet of b.boxes.keys()) boxes.set(sheet, WHOLE_SHEET);
    return { any: false, boxes };
  };

  /** Each whole sheet of a hull. Each box read counts first. */
  const wholeSheets = (hull: Hull): Hull => {
    if (hull.any) return ANY_CELL;
    charge(hull.boxes.size);
    const boxes = new Map<SheetId, Box>();
    for (const sheet of hull.boxes.keys()) boxes.set(sheet, WHOLE_SHEET);
    return { any: false, boxes };
  };

  /** The hull of a call, from the hulls of its arguments (design D6, "Spans" in `graph.ts`). */
  const callHull = (
    node: Extract<FormulaNode, { kind: 'call' }>,
    hullAt: (index: number | null | undefined) => Hull
  ): Hull => {
    switch (node.name) {
      case 'INDEX':
        return hullAt(node.args[0]);
      case 'IF':
        return join(hullAt(node.args[1]), hullAt(node.args[2]));
      case 'IFERROR':
        return join(hullAt(node.args[0]), hullAt(node.args[1]));
      case 'CHOOSE': {
        let hull = NO_CELLS;
        for (let i = 1; i < node.args.length; i += 1) hull = join(hull, hullAt(node.args[i]));
        return hull;
      }
      case 'OFFSET':
        return wholeSheets(hullAt(node.args[0]));
      default:
        return ANY_CELL;
    }
  };

  return { join, operatorHull, wholeSheets, callHull };
}
