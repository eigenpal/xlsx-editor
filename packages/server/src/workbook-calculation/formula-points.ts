/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A point is the position of an x:c (CT_Cell, ECMA-376 Part 1, 18.3.1.4) with an
// x:f (CT_CellFormula, 18.3.1.40). The source converts @r (ST_CellRef, 18.18.7)
// to zero-based coordinates. References can cover whole rows and columns (18.17.2.3).
import { MAX_COLS, cellKey } from '@xlsx-editor.dev/core/store';
import type { CellArea, CellRef, SheetId } from '../formula-engine/source';

type Step = () => void;

interface Point {
  readonly key: number;
  id: number;
}

// A compressed binary trie in row order. Every branch covers a power-of-two interval
// [key, end) and has two nonempty halves. Paths have at most 34 branches, even with
// sorted input (20 row bits and 14 column bits, ECMA-376 Part 1, 18.17.5.1).
type Rows =
  | Point
  | {
      readonly key: number;
      readonly end: number;
      readonly low: Rows;
      readonly high: Rows;
    };

// Find the highest differing bit. Compare rows separately because a key exceeds 32 bits.
function split(rows: Rows, point: Point): Rows {
  const differentRows = Math.floor(rows.key / MAX_COLS) ^ Math.floor(point.key / MAX_COLS);
  const width = differentRows
    ? MAX_COLS * 2 ** (32 - Math.clz32(differentRows))
    : 2 ** (32 - Math.clz32(rows.key ^ point.key));
  const key = Math.floor(point.key / width) * width;
  const before = point.key < rows.key;
  return { key, end: key + width, low: before ? point : rows, high: before ? rows : point };
}

// Insert a new point or remove an existing one. A removal collapses the last branch.
function change(
  rows: Rows | undefined,
  key: number,
  point: Point | undefined,
  step: Step
): Rows | undefined {
  step();
  if (!rows || ('id' in rows && rows.key === key)) return point;
  if ('id' in rows || key < rows.key || key >= rows.end) return point ? split(rows, point) : rows;
  const side = key < (rows.key + rows.end) / 2 ? 'low' : 'high';
  const next = change(rows[side], key, point, step);
  if (!next) return side === 'low' ? rows.high : rows.low;
  // For x:c (CT_Cell, ECMA-376 Part 1, 18.3.1.4) in a single column,
  // a parent can share the row index with its only child. Copy
  // just the changed path so a later split cannot change the other group.
  return {
    key: rows.key,
    end: rows.end,
    low: side === 'low' ? next : rows.low,
    high: side === 'high' ? next : rows.high,
  };
}

function visitRows(
  rows: Rows,
  from: number,
  to: number,
  step: Step,
  accept: (id: number) => void
): void {
  step();
  if ('id' in rows) {
    if (rows.key >= from && rows.key <= to) accept(rows.id);
    return;
  }
  if (rows.end <= from || rows.key > to) return;
  const mid = (rows.key + rows.end) / 2;
  if (from < mid) visitRows(rows.low, from, to, step, accept);
  if (to >= mid) visitRows(rows.high, from, to, step, accept);
}

// Each point belongs to one column group at each width. Only occupied groups exist.
// A group has at most 16 children. It needs its own row index only when
// formulas occupy more than one child. The point itself is shared at all levels.
const WIDTHS = [MAX_COLS, 1024, 64, 4, 1] as const;

interface Group {
  rows?: Rows;
  children?: Map<number, Group>;
}

interface Sheet extends Group {
  readonly points: Map<number, Point>;
}

function update(
  group: Group,
  level: number,
  col: number,
  key: number,
  point: Point | undefined,
  step: Step
): void {
  const width = WIDTHS[level + 1];
  if (!width) {
    group.rows = change(group.rows, key, point, step);
    return;
  }
  step();
  const left = Math.floor(col / width) * width;
  const children = (group.children ??= new Map<number, Group>());
  const child = children.get(left) ?? {};
  update(child, level + 1, col, key, point, step);
  if (child.rows) children.set(left, child);
  else children.delete(left);
  if (children.size > 1) group.rows = change(group.rows, key, point, step);
  else group.rows = children.values().next().value?.rows;
}

/**
 * The caller supplies distinct IDs and validated references. It discards the index on refusal.
 * The caller charges get. All other methods charge the initial lookup and each group and
 * row node they check. Point visits and overwrites take one step. An insertion or deletion
 * changes at most five paths of up to 35 nodes each. Space is linear in the point count.
 * A range takes disjoint column groups and searches rows once per group. Only the two
 * boundary groups at a level need to descend. Each row search costs two boundary paths
 * plus work proportional to the hits.
 */
export class FormulaPoints {
  private readonly sheets = new Map<SheetId, Sheet>();

  get(ref: CellRef): number | undefined {
    return this.sheets.get(ref.sheet)?.points.get(cellKey(ref.row, ref.col))?.id;
  }

  set(ref: CellRef, id: number, step: Step): void {
    step();
    let sheet = this.sheets.get(ref.sheet);
    if (!sheet) {
      sheet = { points: new Map() };
      this.sheets.set(ref.sheet, sheet);
    }
    const key = cellKey(ref.row, ref.col);
    const old = sheet.points.get(key);
    if (old) {
      old.id = id;
      return;
    }
    const point = { key, id };
    sheet.points.set(key, point);
    update(sheet, 0, ref.col, key, point, step);
  }

  delete(ref: CellRef, step: Step): void {
    step();
    const sheet = this.sheets.get(ref.sheet);
    const key = cellKey(ref.row, ref.col);
    if (!sheet?.points.delete(key)) return;
    if (sheet.points.size === 0) this.sheets.delete(ref.sheet);
    else update(sheet, 0, ref.col, key, undefined, step);
  }

  visit(sheet: SheetId, area: CellArea, step: Step, accept: (id: number) => void): void {
    step();
    const root = this.sheets.get(sheet);
    if (!root) return;
    const from = cellKey(area.top, area.left);
    const to = cellKey(area.bottom, area.right);
    if (from === to) {
      const point = root.points.get(from);
      if (point) accept(point.id);
      return;
    }
    const search = (group: Group, left: number, level: number): void => {
      // The key interval is exact once all columns in this group belong to the area.
      if (area.left <= left && left + WIDTHS[level]! - 1 <= area.right) {
        visitRows(group.rows!, from, to, step, accept);
        return;
      }
      const width = WIDTHS[level + 1]!;
      const first = Math.floor(area.left / width) * width;
      if (area.right < first + width) {
        step();
        const child = group.children!.get(first);
        if (child) search(child, first, level + 1);
        return;
      }
      for (const [start, child] of group.children!) {
        step();
        if (start <= area.right && start + width > area.left) search(child, start, level + 1);
      }
    };
    search(root, 0, 0);
  }
}
