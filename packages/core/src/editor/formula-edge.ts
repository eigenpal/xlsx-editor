// The edges of the references of an open formula, as the mouse takes them on the grid. A drag of an
// edge resizes that reference, and leaves the rest of the formula as it is (`formula-draft.ts`).
//
// A cell reference names one or more cells by its corners (`A1-reference`, ECMA-376 Part 1,
// 18.17.2.3 and 18.17.2.3.1). So a drag of the lower edge moves the row of one corner, a drag of the
// right edge moves its column, and a drag of a corner moves both. The opposite corner stays. Past
// it, the two change places. A reference to whole columns has no edge that moves a row, and a
// reference to whole rows has none that moves a column. An edge that a pane or the end of the window
// cuts (`rangeOutline`) is not there to take.
//
// The band of an edge is thin, and never more than a quarter of the cell under the pointer: the
// middle of each cell stays free for a pick. The reference at the caret comes first, as its outline
// is over the others. Then comes a reference to the cell under the pointer, then the first one in
// the text.
//
// The press can be on the other side of the line. `nudge` puts the pointer on the last row or
// column inside the range, so a drag starts from the range as it is. A press that does not move
// is a press on its cell, as with no edge there.
//
// Nothing here has a listener or writes a draft. A look reads at most the 64 references of
// `formulaReferences`, and no cell. The standard does not say how an editor takes a reference from
// the pointer: the test `__tests__/formula-edge.test.ts` holds these rules.

import type { GridPoint, GridRange } from '../contracts/index.ts';
import { MAX_COLS, MAX_ROWS } from '../store/index.ts';
import type { Draft } from './formula-draft-history.ts';
import type { FormulaReference } from './formula-point.ts';
import { hitIn, type ClientPoint, type SeenGrid } from './painted-hit.ts';
import { rangeOutline, type OutlineEdge } from './view-map.ts';

/** CSS pixels on each side of an edge that take it. */
const EDGE_BAND_PX = 3;

/** How far inside its range a nudged pointer is, in window pixels. */
const INSIDE_PX = 0.5;

/** The edge of a reference, or the corner where two of them meet. */
export interface FormulaEdge {
  /** The index of the reference in `formulaReferences`. */
  readonly index: number;
  /** Which end of its rows and of its columns moves, or null for neither. */
  readonly row: 'start' | 'end' | null;
  readonly col: 'start' | 'end' | null;
}

/** An edge that the mouse holds. */
export interface EdgeGrip extends FormulaEdge {
  /** The press, for a release that did not move. */
  readonly press: PointerEvent;
  /** From the place in the range that the drag reads to the pointer, in window pixels. */
  readonly nudge: { readonly x: number; readonly y: number };
  /** The cell at that place. It is not the corner when the last line of the range is hidden. */
  readonly from: GridPoint;
  /** The corner that moves, at the press. */
  readonly corner: GridPoint;
}

/** A place of the window in points of the grid area. */
const pointOf = ({ box, left, top, scale }: SeenGrid, at: ClientPoint) => ({
  x: ((at.clientX - left) / scale.x - box.headWidth) / box.scale,
  y: ((at.clientY - top) / scale.y - box.headHeight) / box.scale,
});

/** The sides of `range` that a drag can move, as they show in the window. */
function sidesOf({ map }: SeenGrid, range: GridRange): readonly OutlineEdge[] {
  const { start, end } = range;
  const allRows = start.row === 0 && end.row === MAX_ROWS - 1;
  const allCols = start.col === 0 && end.col === MAX_COLS - 1;
  return rangeOutline(map, range).filter(({ side }) =>
    side === 'top' || side === 'bottom' ? !allRows : !allCols
  );
}

/**
 * The edge under `at`, or null. `strong` is the index of the reference with the strong outline.
 * An edge is on the cells only, never on a heading.
 */
export function edgeAt(
  seen: SeenGrid,
  at: ClientPoint,
  references: readonly FormulaReference[],
  strong: number | null
): FormulaEdge | null {
  if (references.length === 0) return null;
  const hit = hitIn(seen, at);
  if (hit.kind !== 'cells') return null;
  const { cell } = hit;
  const { columns, rows } = seen.map.geometry;
  const { x, y } = pointOf(seen, at);
  const band = (size: number): number => Math.min(EDGE_BAND_PX / seen.box.scale, size / 4);
  const [dx, dy] = [band(columns.sizeOf(cell.col)), band(rows.sizeOf(cell.row))];
  const near = (v: number, from: number, to: number, d: number): boolean =>
    v >= from - d && v <= to + d;
  let found: FormulaEdge | null = null;
  let best = 0;
  for (const [index, { range }] of references.entries()) {
    const { start, end } = range;
    const inside = near(cell.row, start.row, end.row, 0) && near(cell.col, start.col, end.col, 0);
    const rank = index === strong ? 3 : inside ? 2 : 1;
    if (rank <= best) continue;
    const taken = new Set<OutlineEdge['side']>();
    for (const e of sidesOf(seen, range)) {
      const flat = e.side === 'top' || e.side === 'bottom';
      const [w, h] = flat ? [e.length, 0] : [0, e.length];
      if (near(x, e.x, e.x + w, dx) && near(y, e.y, e.y + h, dy)) taken.add(e.side);
    }
    if (taken.size === 0) continue;
    const row = taken.has('bottom') ? 'end' : taken.has('top') ? 'start' : null;
    const col = taken.has('right') ? 'end' : taken.has('left') ? 'start' : null;
    [found, best] = [{ index, row, col }, rank];
  }
  return found;
}

/** Take `edge` of `range` with the press `e`. `anchor` is the corner that stays. */
export function gripEdge(
  seen: SeenGrid,
  e: PointerEvent,
  edge: FormulaEdge,
  range: GridRange
): { readonly edge: EdgeGrip; readonly anchor: GridPoint } {
  const { start, end } = range;
  const sides = sidesOf(seen, range);
  const line = (side: OutlineEdge['side']) => sides.find((s) => s.side === side);
  const off = (v: number, last: boolean): number =>
    last ? Math.max(0, v + INSIDE_PX) : Math.min(0, v - INSIDE_PX);
  const at = pointOf(seen, e);
  const across = edge.col && line(edge.col === 'end' ? 'right' : 'left');
  const down = edge.row && line(edge.row === 'end' ? 'bottom' : 'top');
  const nudge = {
    x: across ? off((at.x - across.x) * seen.box.scale * seen.scale.x, edge.col === 'end') : 0,
    y: down ? off((at.y - down.y) * seen.box.scale * seen.scale.y, edge.row === 'end') : 0,
  };
  const corner = {
    row: edge.row === 'start' ? start.row : end.row,
    col: edge.col === 'start' ? start.col : end.col,
  };
  const anchor = {
    row: edge.row === 'start' ? end.row : start.row,
    col: edge.col === 'start' ? end.col : start.col,
  };
  const hit = hitIn(seen, nudged({ nudge }, e));
  const from = hit.kind === 'cells' ? hit.cell : corner;
  return { edge: { ...edge, press: e, nudge, from, corner }, anchor };
}

/** Where a drag of an edge reads the pointer `e`. A drag of no edge reads it where it is. */
export const nudged = (edge: Pick<EdgeGrip, 'nudge'> | undefined, e: ClientPoint): ClientPoint => ({
  clientX: e.clientX - (edge?.nudge.x ?? 0),
  clientY: e.clientY - (edge?.nudge.y ?? 0),
});

/** The corner of the range when the pointer of the drag is on `cell`. */
export function cornerAt({ row, col, from, corner }: EdgeGrip, cell: GridPoint): GridPoint {
  return {
    row: row && cell.row !== from.row ? cell.row : corner.row,
    col: col && cell.col !== from.col ? cell.col : corner.col,
  };
}

/**
 * The draft with the resized reference `next` in place of `base`, and the caret where it was in
 * `before`: a resize is no typing. A caret inside the reference goes after it.
 */
export function withCaret(before: Draft, base: Draft, next: Draft): Draft {
  if (next.text === before.text) return before;
  const at = before.end;
  const caret =
    at <= base.start ? at : at < base.end ? next.end : at + next.text.length - base.text.length;
  return { text: next.text, start: caret, end: caret };
}

/** Show the resize cursor of `edge` over the grid (`editor.css`), or remove it. */
export function showEdgeCursor(stage: HTMLElement, edge: FormulaEdge | null): void {
  if (!edge) return void delete stage.dataset.formulaEdge;
  const both = edge.row === edge.col ? 'falling' : 'rising';
  const now = !edge.col ? 'row' : !edge.row ? 'column' : both;
  if (stage.dataset.formulaEdge !== now) stage.dataset.formulaEdge = now;
}
