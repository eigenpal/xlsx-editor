// Where a formula drag (`formula-draft.ts`) goes from a point of the window: the cell under the
// pointer, or the next cell of a pointer that is outside the cells that scroll. A line is a row or
// a column. The rules are the same for both axes.
//
// The frozen lines (`x:pane`, `CT_Pane`, ECMA-376 Part 1, 18.3.1.66) stay in place, so they cover
// the lines that scrolled away before the first one that shows. A drag inside the lines that scroll
// that comes over the frozen lines first goes back through the covered lines, and scrolls them in.
// At the start of the scroll it takes the frozen line under the pointer. A drag that starts or
// already ends on a frozen line takes the line under the pointer at once. The standard does not say
// how an editor takes a reference from the pointer: the test `__tests__/formula-drag-scroll.test.ts`
// holds these rules.
//
// A scroll of the user moves other cells under a pointer that holds still, so the drag follows it
// (`noteScroll`). It does not follow a scroll that shows its own new cell: that would select one
// more cell after each step.
//
// A pointer that rests outside the cells goes on: after each paint, one timer takes one more step in
// that direction. It stops at the release, at each end of a drag, when the field loses the keyboard,
// and where the sheet has no more lines. The same timer takes the cell that comes under the pointer
// when the user scrolls the grid in the drag.
//
// The page can move the grid under the pointer too. `held` is the line that the drag then stays on
// (`grid-motion.ts`). It counts only inside the cells: outside, the drag goes on as before.
//
// Nothing here writes or scrolls. The cost does not depend on the size of the sheet.

import type { GridPoint } from '../contracts/index.ts';
import type { AxisIndex } from '../layout/index.ts';
import { frozenSpan, type FrozenSpan } from '../layout/panes.ts';
import type { Draft, PickedDrag } from './formula-draft-history.ts';
import type { PaintedGrid } from './grid-resize.ts';
import { seenGrid, type ClientPoint } from './painted-hit.ts';
import { scrollToShow } from './view-map.ts';

/** The pointer of a drag, and what it needs to go on with no pointer event. */
export interface DragPointer {
  /** Where the pointer is, or null before the drag moves and while no step can follow. */
  at: ClientPoint | null;
  /** The pointer is outside the cells, so the drag goes on while it rests. */
  out: boolean;
  /** The scroll that the drag knows, in points, or null to take the scroll of the next paint. */
  scroll: { readonly x: number; readonly y: number } | null;
  /** The user scrolled the grid, so another cell can be under the pointer. */
  scrolled: boolean;
}

/** A drag on the grid that writes a reference in an open formula. */
export interface FormulaDrag extends PickedDrag, DragPointer {
  readonly pointerId: number;
  readonly base: Draft;
  readonly anchor: GridPoint;
  /** `GridPointer.state` at the press: the sheet, the revision, the zoom, and the mode. */
  readonly state: string;
  /** Where the press was, until the pointer moves past `DRAG_SLOP`. */
  from: ClientPoint | null;
  cell: GridPoint;
  /** The text that the drag wrote last, and its reference as the live region says it. */
  text: string;
  words: string;
}

/** The drag of the press `e` at `cell`, before it writes. */
export function startDrag(
  e: PointerEvent,
  scroll: { readonly scrollX: number; readonly scrollY: number },
  start: Pick<FormulaDrag, 'field' | 'before' | 'live' | 'base' | 'anchor' | 'state' | 'cell'>
): FormulaDrag {
  return {
    ...start,
    pointerId: e.pointerId,
    from: { clientX: e.clientX, clientY: e.clientY },
    at: null,
    out: false,
    scroll: { x: scroll.scrollX, y: scroll.scrollY },
    scrolled: false,
    text: start.before.text,
    words: '',
    last: null,
    native: true,
    wrote: false,
  };
}

/** The part of a point that puts an offset in the line before it. */
const JUST_BEFORE = 1 / 1024;

/** The time between a paint and the next step of a drag that rests outside the cells, in ms. */
export const REPEAT_MS = 50;

/** How far the body moves, in CSS pixels, before the user scrolled it: a container rounds. */
const SCROLL_SLOP = 2;

/** One axis of the painted window, in points. */
interface DragAxis {
  readonly axis: AxisIndex;
  readonly band: FrozenSpan;
  readonly scroll: number;
  readonly size: number;
}

/** A line that a drag goes to, and whether its pointer is outside the lines it can point at. */
interface DragLine {
  readonly line: number;
  readonly outside: boolean;
}

/**
 * The line of a drag from line `anchor` to line `was`, with its pointer at `p` of the window.
 * Outside, it is the line that would be there with the headings, the frozen lines, and the window
 * edge away, up to the last line that shows. `rests`: the pointer rests, so the drag goes on from
 * `was`: never back, and past a line that shows in part.
 */
function lineAt(
  { axis, band, scroll, size }: DragAxis,
  p: number,
  anchor: number,
  was: number,
  rests: boolean
): DragLine {
  const body = axis.offsetOf(band.end);
  const start = axis.offsetOf(band.first);
  const frozen = body - start;
  if (p < frozen && scroll > 0 && anchor >= band.end && was >= band.end) {
    const line = axis.indexAt(Math.max(body, body + scroll + p - frozen));
    if (!rests || line < was) return { line, outside: true };
    if (was > axis.indexAt(body))
      return { line: axis.indexAt(axis.offsetOf(was) - JUST_BEFORE), outside: true };
    // No covered line is left: the frozen line under the pointer comes next.
  }
  const last = axis.total - JUST_BEFORE;
  const offset = p < frozen ? start + Math.max(0, p) : start + p + scroll;
  const line = axis.indexAt(Math.min(offset, last));
  if (p < size || !rests) return { line, outside: p < 0 || p >= size };
  if (line > was || was < band.end) return { line: Math.max(line, was), outside: true };
  // The line `was` fills the window: the next one that shows comes after it.
  const next = axis.indexAt(Math.min(axis.offsetOf(was + 1), last));
  return { line: Math.max(was, next), outside: true };
}

/**
 * The cell that a drag takes at the window point `at`, and whether the point is outside the cells
 * that it can point at (`lineAt`). `anchor` and `cell` are the ends of the drag now. `held` is the
 * cell that the drag reads inside the cells (`HeldLines`).
 */
export function dragTarget(
  grid: PaintedGrid,
  at: ClientPoint,
  { anchor, cell }: { readonly anchor: GridPoint; readonly cell: GridPoint },
  rests: boolean,
  held: GridPoint | null = null
): { readonly cell: GridPoint; readonly outside: boolean } {
  const { map, box, left, top, scale } = seenGrid(grid);
  const { rows, columns } = map.geometry;
  const x = ((at.clientX - left) / scale.x - box.headWidth) / box.scale;
  const y = ((at.clientY - top) / scale.y - box.headHeight) / box.scale;
  const across: DragAxis = {
    axis: columns,
    band: frozenSpan(map.frozen, 'cols'),
    scroll: Math.max(0, map.scrollX),
    size: map.width,
  };
  const down: DragAxis = {
    axis: rows,
    band: frozenSpan(map.frozen, 'rows'),
    scroll: Math.max(0, map.scrollY),
    size: map.height,
  };
  const col = lineAt(across, x, anchor.col, cell.col, rests);
  const row = lineAt(down, y, anchor.row, cell.row, rests);
  const inside = {
    row: row.outside || !held ? row.line : held.row,
    col: col.outside || !held ? col.line : held.col,
  };
  return { cell: inside, outside: row.outside || col.outside };
}

/** The scroll of the grid after the editor shows `cell`. */
export const scrollShowing = ({ map }: PaintedGrid, cell: GridPoint): DragPointer['scroll'] =>
  scrollToShow(map, cell);

/**
 * Follow a paint. Returns whether the user scrolled the grid since the scroll that the drag knows.
 * Before the pointer moves, the drag has no step to take for it.
 */
export function noteScroll(drag: DragPointer, { map, box }: PaintedGrid): boolean {
  const { at, scroll } = drag;
  const now = { x: map.scrollX, y: map.scrollY };
  const far = scroll ? Math.max(Math.abs(now.x - scroll.x), Math.abs(now.y - scroll.y)) : 0;
  const scrolled = far * box.scale >= SCROLL_SLOP;
  // A slow scroll adds up: the drag keeps the scroll that it knows until then.
  if (scroll && !scrolled) return false;
  if (at && scrolled) drag.scrolled = true;
  drag.scroll = now;
  return scrolled;
}
