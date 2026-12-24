/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A reference covers empty addresses too (ECMA-376 Part 1, 18.17.2.3.1).
// Index its rectangle once. The stored cells and the size of the rectangle
// do not control the allocation. The caller charges each reference before
// insertion and discards the whole in-progress patch if a charge fails.
import { cellKey } from '../formula-engine/graph';
import type { CellArea, CellRef, SheetId } from '../formula-engine/source';
import { GraphStopped } from './budget';

type Step = () => void;
type Visit = (id: number) => void;

type Readers = number | Set<number>;

function updateReaders(
  current: Readers | undefined,
  id: number,
  add: boolean
): Readers | undefined {
  if (current === undefined) return add ? id : undefined;
  if (typeof current === 'number') {
    if (add) return current === id ? current : new Set([current, id]);
    return current === id ? undefined : current;
  }
  if (add) current.add(id);
  else current.delete(id);
  return current.size ? current : undefined;
}

function visitReaders(readers: Readers, step: Step, accept: Visit) {
  if (typeof readers === 'number') accept(readers);
  else
    for (const id of readers) {
      step();
      accept(id);
    }
}

/** Most individual inputs have one reader. Allocate a set only for a fork. */
export class ReaderSets<K> {
  readonly #rows = new Map<K, Readers>();
  get empty(): boolean {
    return this.#rows.size === 0;
  }

  change(key: K, id: number, add: boolean): void {
    const readers = updateReaders(this.#rows.get(key), id, add);
    if (readers === undefined) this.#rows.delete(key);
    else this.#rows.set(key, readers);
  }

  *ids(key: K, step: Step): Generator<number> {
    step();
    const row = this.#rows.get(key);
    if (typeof row === 'number') yield row;
    else if (row)
      for (const id of row) {
        step();
        yield id;
      }
  }

  visit(key: K, step: Step, accept: Visit): void {
    step();
    const row = this.#rows.get(key);
    if (row !== undefined) visitReaders(row, step, accept);
  }
}

// An AVL node holds the union bounds of both children and its own area.
// A value edit reads only intersecting subtrees. Inserting a new formula
// updates the path from the leaf to the root, never the whole worksheet.
// Group identical ranges (ECMA-376 Part 1, 18.17.2.3.1) by rectangle.
// A second formula reading the same column adds only its identity.
interface ReaderEdit {
  readonly id: number;
  readonly add: boolean;
}
class Branch {
  low: Branch | null = null;
  high: Branch | null = null;
  height = 1;
  top: number;
  left: number;
  bottom: number;
  right: number;
  constructor(
    public area: CellArea,
    public readers: Readers
  ) {
    const { top, left, bottom, right } = area;
    this.top = top;
    this.left = left;
    this.bottom = bottom;
    this.right = right;
  }
}
function compare(a: CellArea, b: CellArea) {
  return a.top - b.top || a.left - b.left || a.bottom - b.bottom || a.right - b.right;
}

const height = (n: Branch | null) => n?.height ?? 0;
function refresh(n: Branch) {
  const { area: a } = n;
  const { low: l, high: h } = n;
  n.height = 1 + Math.max(height(l), height(h));
  n.top = Math.min(a.top, l?.top ?? a.top, h?.top ?? a.top);
  n.left = Math.min(a.left, l?.left ?? a.left, h?.left ?? a.left);
  n.bottom = Math.max(a.bottom, l?.bottom ?? a.bottom, h?.bottom ?? a.bottom);
  n.right = Math.max(a.right, l?.right ?? a.right, h?.right ?? a.right);
  return n;
}
function rotate(n: Branch, side: 'low' | 'high') {
  const opposite = side === 'low' ? 'high' : 'low';
  const pivot = n[side]!;
  n[side] = pivot[opposite];
  pivot[opposite] = refresh(n);
  return refresh(pivot);
}

function change(
  n: Branch | null,
  area: CellArea,
  edit: ReaderEdit | null,
  step: Step,
  depth = 0
): Branch | null {
  // At height 32 even the sparsest AVL tree exceeds the reference ceiling.
  if (depth >= 32) throw new GraphStopped('references');
  step();
  if (!n) return edit?.add ? new Branch(area, edit.id) : null;
  const order = compare(area, n.area);
  if (order < 0) n.low = change(n.low, area, edit, step, depth + 1);
  else if (order > 0) n.high = change(n.high, area, edit, step, depth + 1);
  else {
    if (edit) {
      const readers = updateReaders(n.readers, edit.id, edit.add);
      if (readers !== undefined) {
        n.readers = readers;
        return n;
      }
    }
    if (!n.low) return n.high;
    if (!n.high) return n.low;
    let next = n.high;
    while (next.low) {
      step();
      next = next.low;
    }
    // Move the entire successor. The null edit removes its old node without
    // removing any of the readers we moved.
    n.area = next.area;
    n.readers = next.readers;
    n.high = change(n.high, next.area, null, step, depth + 1);
  }
  const balance = height(n.low) - height(n.high);
  if (balance > 1) {
    const l = n.low!;
    if (height(l.high) > height(l.low)) n.low = rotate(l, 'high');
    return rotate(n, 'low');
  }
  if (balance < -1) {
    const h = n.high!;
    if (height(h.low) > height(h.high)) n.high = rotate(h, 'low');
    return rotate(n, 'high');
  }
  return refresh(n);
}

// Batch metadata changes also need rectangle queries. This set stores
// point changes as rectangles so a whole-column reader can find them
// without scanning every changed cell or row.
export class ChangedAreas {
  readonly #roots = new Map<SheetId, Branch>();
  put(sheet: SheetId, area: CellArea, step: Step) {
    this.#roots.set(
      sheet,
      change(this.#roots.get(sheet) ?? null, area, { id: 0, add: true }, step)!
    );
  }
  *intersects(sheet: SheetId, box: CellArea): Generator<undefined, boolean> {
    const root = this.#roots.get(sheet);
    if (!root) return false;
    const pending = [root];
    const overlaps = (a: CellArea) =>
      a.left <= box.right && box.left <= a.right && a.top <= box.bottom && box.top <= a.bottom;
    while (pending.length) {
      yield undefined;
      const n = pending.pop()!;
      if (!overlaps(n)) continue;
      if (overlaps(n.area)) return true;
      if (n.low) pending.push(n.low);
      if (n.high) pending.push(n.high);
    }
    return false;
  }
}

export class ReverseEdges {
  readonly #points = new Map<SheetId, ReaderSets<number>>();
  readonly #ranges = new Map<SheetId, Branch>();

  change(sheet: SheetId, area: CellArea, id: number, add: boolean, step: Step): void {
    step();
    if (area.top === area.bottom && area.left === area.right) {
      let points = this.#points.get(sheet);
      if (!points) {
        if (!add) return;
        this.#points.set(sheet, (points = new ReaderSets()));
      }
      points.change(cellKey(area.top, area.left), id, add);
      if (points.empty) this.#points.delete(sheet);
      return;
    }
    const root = change(this.#ranges.get(sheet) ?? null, area, { id, add }, step);
    if (root) this.#ranges.set(sheet, root);
    else this.#ranges.delete(sheet);
  }

  /** One visit per matching edge. The planner deduplicates formula identities. */
  visit({ sheet, row, col }: CellRef, step: Step, accept: Visit): void {
    step();
    this.#points.get(sheet)?.visit(cellKey(row, col), step, accept);
    const root = this.#ranges.get(sheet);
    if (!root) return;
    const pending = [root];
    while (pending.length) {
      step();
      const n = pending.pop()!;
      if (n.top > row || n.bottom < row || n.left > col || n.right < col) continue;
      const { area, readers } = n;
      if (area.top <= row && area.bottom >= row && area.left <= col && area.right >= col)
        visitReaders(readers, step, accept);
      if (n.low) pending.push(n.low);
      if (n.high) pending.push(n.high);
    }
  }
}
