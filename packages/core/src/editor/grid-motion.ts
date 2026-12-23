// How a selection drag reads the grid while the grid moves under the pointer. A press can commit
// an open edit, and the page can take new results while the button is down. Then a row can get
// another height, or the page can move the editor, and other cells come under a pointer that did
// not move. (A status message above the grid waits for its room until the release, so it moves no
// cell: `strip-hold.ts`.)
//
// A drag selects to the cell that the user sees under the pointer. There is one exception, on each
// axis: when the grid moved, the row (or column) that the drag last read stays the one that it
// reads while the pointer stays where that row was. So a drag straight to the side selects cells
// of the pressed row only. When the pointer leaves that place, the drag reads what is under it
// again. The movement is never subtracted from a later position of the pointer: that would select
// a row that the user does not point at, also one that is out of view.
//
// After a scroll of the user, the drag reads what the scroll brought under the pointer: the user
// moved the cells. The same holds for a scroll of the page around the editor.
//
// The row heights are `x:row/@ht` (`CT_Row`, ECMA-376 Part 1, 18.3.1.73) or fit the content. The
// frozen band (`CT_Pane`, 18.3.1.66) does not scroll. The standard does not describe a pointer.
// `__tests__/press-grid-moves.test.ts` and `scripts/verify-demo-double-click.ts` hold the rule.

import type { GridPoint } from '../contracts/index.ts';
import type { AxisIndex } from '../layout/index.ts';
import { frozenSpan } from '../layout/panes.ts';
import type { PaintedGrid } from './grid-resize.ts';
import { windowScale } from './host-frame.ts';
import { seenGrid, type ClientPoint, type SeenGrid } from './painted-hit.ts';
import { cellAtPoint } from './view-map.ts';

/** A pair of values, one for each axis: window pixels, or a scroll in points. */
export interface AxisPair {
  readonly x: number;
  readonly y: number;
}

/** The scroll container of the stage, whose own scroll never moves the sticky stage. */
const scrollerOf = (stage: HTMLElement): HTMLElement | null => stage.closest('.xlsx-scroller');

/** The scroll of the page and of each container around the grid, in CSS pixels. */
function outerScroll(stage: HTMLElement): AxisPair {
  let [x, y] = [0, 0];
  let el: Element | null = scrollerOf(stage)?.parentElement ?? null;
  while (el) {
    x += el.scrollLeft;
    y += el.scrollTop;
    const root = el.parentElement ? null : el.getRootNode();
    el = el.parentElement ?? (root as Partial<ShadowRoot> | null)?.host ?? null;
  }
  return { x, y };
}

/** One axis of a painted grid, in points of its grid area. */
interface GridAxis {
  readonly lines: AxisIndex;
  /** The frozen band: its lines do not scroll. */
  readonly band: { readonly first: number; readonly end: number };
  readonly scroll: number;
  /** The size of the grid area. */
  readonly size: number;
  /** The window pixel of a point of the grid area. */
  toWindow(at: number): number;
}

function axisOf({ map, box, left, top, scale: scales }: SeenGrid, axis: 'x' | 'y'): GridAxis {
  const [corner, scale] = [axis === 'x' ? left : top, scales[axis]];
  const head = axis === 'x' ? box.headWidth : box.headHeight;
  const toWindow = (at: number) => corner + (head + at * box.scale) * scale;
  return axis === 'x'
    ? {
        lines: map.geometry.columns,
        band: frozenSpan(map.frozen, 'cols'),
        scroll: Math.max(0, map.scrollX),
        size: map.width,
        toWindow,
      }
    : {
        lines: map.geometry.rows,
        band: frozenSpan(map.frozen, 'rows'),
        scroll: Math.max(0, map.scrollY),
        size: map.height,
        toWindow,
      };
}

/** Where a row or a column is, in window pixels: the whole line, and the part of it that shows. */
interface LinePlace {
  readonly start: number;
  readonly end: number;
  readonly from: number;
  readonly to: number;
}

function placeOf(grid: GridAxis, line: number): LinePlace {
  const { lines, band, size, toWindow } = grid;
  const scrolls = line >= band.end;
  const origin = lines.offsetOf(band.first) + (scrolls ? grid.scroll : 0);
  const [start, end] = [lines.offsetOf(line) - origin, lines.offsetOf(line + 1) - origin];
  // A line that scrolls shows after the frozen band only.
  const first = scrolls ? lines.offsetOf(band.end) - lines.offsetOf(band.first) : 0;
  return {
    start: toWindow(start),
    end: toWindow(end),
    from: toWindow(Math.max(start, first)),
    to: toWindow(Math.min(end, size)),
  };
}

/** A smaller change of a place, in window pixels, is rounding, not a movement. */
const SAME_PLACE = 0.5;

/** The row and the column that a drag last read, and where they were then. */
export class HeldLines {
  #x: { readonly line: number; readonly place: LinePlace } | null = null;
  #y: { readonly line: number; readonly place: LinePlace } | null = null;
  #at: ClientPoint;
  #stage: HTMLElement;
  #seen: SeenGrid;
  #scene: readonly unknown[];
  #outer: AxisPair;
  /** Where the grid was at the last paint, or at the press, for `takeMove`. */
  #corner: { readonly at: AxisPair; readonly outer: AxisPair };
  /** How far past the place of a line the pointer can go, in window pixels, and still be on it. */
  readonly #slop: number;

  /** A press at `e`, on the grid as painted then, with what else the paint shows (`scene`). */
  constructor(
    e: ClientPoint,
    stage: HTMLElement,
    seen: SeenGrid,
    scene: readonly unknown[],
    slop: number
  ) {
    [this.#at, this.#stage, this.#seen, this.#scene, this.#slop] = [e, stage, seen, scene, slop];
    this.#outer = outerScroll(stage);
    this.#corner = { at: { x: seen.left, y: seen.top }, outer: this.#outer };
    this.read(e, stage, seen, scene);
  }

  /** The cell that a drag to `e` selects to. */
  read(e: ClientPoint, stage: HTMLElement, seen: SeenGrid, scene: readonly unknown[]): GridPoint {
    const outer = outerScroll(stage);
    // Another surface, sheet or zoom shows other cells everywhere.
    const same =
      stage === this.#stage &&
      seen.box.scale === this.#seen.box.scale &&
      scene.every((part, i) => part === this.#scene[i]) &&
      outer.x === this.#outer.x &&
      outer.y === this.#outer.y;
    if (!same) this.forget();
    // The fields of the event only: an event keeps its DOM target.
    this.#at = { clientX: e.clientX, clientY: e.clientY };
    [this.#stage, this.#seen, this.#scene, this.#outer] = [stage, seen, scene, outer];
    return { row: this.#line('y', e.clientY), col: this.#line('x', e.clientX) };
  }

  /**
   * How far the page moved the grid in the window since the last call, or since the press, in CSS
   * pixels. A paint reads it once, with the size of the window. A scroll of the page is no such
   * movement: it moves the grid and what is around it, and takes no room from the grid.
   */
  takeMove(): AxisPair {
    const { left, top } = this.#stage.getBoundingClientRect();
    const [was, outer] = [this.#corner, outerScroll(this.#stage)];
    this.#corner = { at: { x: left, y: top }, outer };
    if (outer.x !== was.outer.x || outer.y !== was.outer.y) return { x: 0, y: 0 };
    const scale = windowScale(this.#stage);
    return { x: (left - was.at.x) / scale.x, y: (top - was.at.y) / scale.y };
  }

  /** The user scrolled the grid, or its cells moved: the lines under the pointer are others. */
  forget(): void {
    this.#x = this.#y = null;
  }

  /** Follow a paint. After a scroll of the user, take the lines that it brought to the pointer. */
  painted(grid: PaintedGrid | null, scene: readonly unknown[]): void {
    if (grid && !this.#x && !this.#y) this.read(this.#at, grid.stage, seenGrid(grid), scene);
  }

  #line(axis: 'x' | 'y', at: number): number {
    const grid = axisOf(this.#seen, axis);
    const held = axis === 'x' ? this.#x : this.#y;
    if (held && this.#stays(held.place, placeOf(grid, held.line), at)) return held.line;
    const zero = grid.toWindow(0);
    // One point of the grid area, in window pixels.
    const point = Math.max(0, at - zero) / (grid.toWindow(1) - zero);
    const cell = cellAtPoint(this.#seen.map, axis === 'x' ? point : 0, axis === 'y' ? point : 0);
    const line = axis === 'x' ? cell.col : cell.row;
    // Outside the window of the grid, the drag scrolls on with each move, so it holds no line.
    const inside = at >= zero && at < grid.toWindow(grid.size);
    const next = inside ? { line, place: placeOf(grid, line) } : null;
    if (axis === 'x') this.#x = next;
    else this.#y = next;
    return line;
  }

  /** Whether a line went from `was` to `now` with the pointer still where the line was. */
  #stays(was: LinePlace, now: LinePlace, at: number): boolean {
    const moved = Math.max(Math.abs(now.start - was.start), Math.abs(now.end - was.end));
    return moved > SAME_PLACE && at >= was.from - this.#slop && at < was.to + this.#slop;
  }
}
