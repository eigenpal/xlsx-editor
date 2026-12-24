// The colored outlines of the cells that an open formula refers to, and the dashed outline of the
// range that the pointer is about to put in it. A cell reference designates one or more cells
// (ECMA-376 Part 1, 18.17.2.3), and `ST_Ref` (18.18.62) names a range by two corners. So the
// outlines need the two corners only: no cell is read, and a reference to whole columns costs the
// same as a reference to one cell. The standard does not say how an editor marks a reference.
//
// The view map places each range (`view-map.ts`). A frozen pane (`CT_Pane`, 18.3.1.66) and the
// scrolling pane each show their own part, so a range has at most four parts. A side that a pane
// seam or the end of the window cuts has no line. Hidden rows and columns (`x:row/@hidden`,
// `CT_Row`, 18.3.1.73, and `x:col/@hidden`, `CT_Col`, 18.3.1.13) have no size in the geometry, so
// a range of hidden lines has no part.
//
// The outlines are in a layer of the stage over the selection and under the headings and the cell
// editor. The layer is clipped to the grid area, and never takes the pointer, so it changes no
// scroll size and no focus. The canvas of the workbook has no part of it. The colors are in
// `editor.css`: the class of each color also serves the text of the reference in the formula.
//
// The outlines of a stored formula (`formula-inspection.ts`) are quiet: a thinner line and a lighter
// tint, in a layer under the selection. So the selected range and the dashes of a pending copy stay
// complete over them.
// The edge of a reference that the pointer can drag (`formula-edge.ts`) has a thick bar on its line.
//
// The bottom line lies mostly below the range. A cell with no vertical alignment puts its text at
// the bottom (`CT_CellAlignment/@vertical`, 18.8.1), so a line inside the last row covers the
// digits. The top line stays inside: above the range, it covers the digits of the row before.

import type { GridRange } from '../contracts/index.ts';
import { showEdgeCursor, type FormulaEdge } from './formula-edge.ts';
import type { PaintedGrid } from './grid-resize.ts';
import type { VisibleArea } from './host-frame.ts';
import { rangeOutline, rangeRects } from './view-map.ts';

/** The most references that get an outline. The rest of a longer formula has none. */
const MAX_OUTLINES = 64;

/** The width of the line of an outline, and of the reference at the caret, in CSS pixels. */
const LINE = 2;
const ACTIVE_LINE = 3;
/** The same two widths for a stored formula. */
const QUIET_LINE = 1;
const QUIET_ACTIVE_LINE = 2;
/** The part of the bottom line that stays inside the range, so an editor below hides not all. */
const BOTTOM_INSIDE = 1;
/** The width of the bar on an edge that a drag moves, in CSS pixels. */
const EDGE_BAR = 4;

/** One reference of the formula: its cells on the shown sheet, its color, and its text span. */
interface OutlinedReference {
  readonly range: GridRange;
  /** The color of the reference, 0 to 5: the class `xlsx-formula-color-<n>` of `editor.css`. */
  readonly color: number;
  readonly start: number;
  readonly end: number;
}

/** One part of an outline: its classes and its inline style. */
interface Part {
  readonly className: string;
  readonly style: string;
}

const px = (v: number): string => `${Math.round(v * 100) / 100}px`;

/** The place of a box in its parent, in CSS pixels. */
const placeStyle = (x: number, y: number, width: number, height: number): string =>
  `left:${px(x)};top:${px(y)};width:${px(Math.max(0, width))};height:${px(Math.max(0, height))}`;

/** Add the parts of `range` that show in the window to `out`, one for each pane. */
function addParts(
  out: Part[],
  { map, box }: PaintedGrid,
  range: GridRange,
  className: string,
  line: number
): void {
  // A frozen band larger than the window gives a part past its end, with no size.
  const rects = rangeRects(map, range).filter((r) => r.width > 0 && r.height > 0);
  if (rects.length === 0) return;
  const sides = new Set(rangeOutline(map, range).map((edge) => edge.side));
  // The parts share their pane spans, so the outer parts have equal positions, not near ones.
  const firstX = Math.min(...rects.map((r) => r.x));
  const lastX = Math.max(...rects.map((r) => r.x));
  const firstY = Math.min(...rects.map((r) => r.y));
  const lastY = Math.max(...rects.map((r) => r.y));
  for (const r of rects) {
    const top = sides.has('top') && r.y === firstY;
    const right = sides.has('right') && r.x === lastX;
    const bottom = sides.has('bottom') && r.y === lastY;
    const left = sides.has('left') && r.x === firstX;
    const width = r.width * box.scale;
    const height = r.height * box.scale;
    // The lines are no thicker than the part has room for.
    const across = Math.min(line, left && right ? width / 2 : width);
    const down = Math.min(line, top && bottom ? height / 2 : height);
    // The bottom line leaves the part as far as the window has room, and is never thinner.
    const room = (map.height - r.y - r.height) * box.scale;
    const below = bottom ? Math.max(0, Math.min(down - BOTTOM_INSIDE, room)) : 0;
    out.push({
      className,
      style: [
        placeStyle(r.x * box.scale, r.y * box.scale, width, height + below),
        `--xlsx-outline-top:${px(top ? down : 0)}`,
        `--xlsx-outline-right:${px(right ? across : 0)}`,
        `--xlsx-outline-bottom:${px(bottom ? down : 0)}`,
        `--xlsx-outline-left:${px(left ? across : 0)}`,
      ].join(';'),
    });
  }
}

/** Add the bar on each side of `reference` that `edge` moves. */
function addBars(
  out: Part[],
  { map, box }: PaintedGrid,
  { range, color }: OutlinedReference,
  edge: FormulaEdge
): void {
  const className = `xlsx-formula-edge xlsx-formula-color-${color}`;
  const row = edge.row && (edge.row === 'end' ? 'bottom' : 'top');
  const col = edge.col && (edge.col === 'end' ? 'right' : 'left');
  for (const { side, x, y, length } of rangeOutline(map, range)) {
    if (side !== row && side !== col) continue;
    const [left, top, long] = [x * box.scale, y * box.scale, length * box.scale];
    const half = EDGE_BAR / 2;
    const style =
      side === row
        ? placeStyle(left, top - half, long, EDGE_BAR)
        : placeStyle(left - half, top, EDGE_BAR, long);
    out.push({ className, style });
  }
}

/** The outlines of the references of one open formula on the painted grid. */
export class FormulaOutlines {
  #layer: HTMLElement | null = null;
  #layerStyle = '';
  /** What each child of the layer shows, in order. */
  #parts: readonly Part[] = [];
  readonly #quiet: boolean;

  /** `quiet`: the outlines of a stored formula, under the selection. */
  constructor(quiet = false) {
    this.#quiet = quiet;
  }

  /**
   * Show the outlines of `references` on `grid`, the last paint, and remove the previous ones. The
   * reference at index `active` holds the caret: its line is thicker and over the others. `hover`
   * is the range under the pointer, over them all. `edge` is the edge of a reference that the
   * pointer holds or can take. Call it after each paint, scroll, and zoom.
   * Elements that show the same thing as before stay untouched, so a pointer move is cheap.
   */
  show(
    grid: PaintedGrid,
    references: readonly OutlinedReference[],
    hover: GridRange | null,
    active: number | null,
    edge: FormulaEdge | null = null
  ): void {
    showEdgeCursor(grid.stage, edge);
    const parts: Part[] = [];
    const line = this.#quiet ? QUIET_LINE : LINE;
    const caret = active === null ? undefined : references[active];
    // One outline for each range: the tints of a repeated reference would add up. The reference at
    // the caret always has one, also past the limit.
    const seen = new Set<string>();
    const isNew = ({ start, end }: GridRange): boolean => {
      const key = `${start.row},${start.col},${end.row},${end.col}`;
      return !seen.has(key) && !!seen.add(key);
    };
    if (caret) isNew(caret.range);
    const others = Math.min(references.length, caret ? MAX_OUTLINES - 1 : MAX_OUTLINES);
    for (let i = 0; i < others; i += 1) {
      const { range, color } = references[i]!;
      if (isNew(range))
        addParts(parts, grid, range, `xlsx-formula-outline xlsx-formula-color-${color}`, line);
    }
    if (caret) {
      const className = `xlsx-formula-outline xlsx-formula-outline--active xlsx-formula-color-${caret.color}`;
      addParts(parts, grid, caret.range, className, this.#quiet ? QUIET_ACTIVE_LINE : ACTIVE_LINE);
    }
    if (hover)
      addParts(parts, grid, hover, 'xlsx-formula-outline xlsx-formula-outline--hover', LINE);
    const held = edge && references[edge.index];
    if (held) addBars(parts, grid, held, edge);
    if (parts.length === 0) this.clear();
    else this.#draw(grid, parts);
  }

  /** The box around the outline of the reference at the caret, in window px, or null. */
  get active(): VisibleArea | null {
    return this.#bounds('.xlsx-formula-outline--active');
  }

  /** The dashed range before a choice enters the draft. It can cross a frozen pane. */
  get offered(): VisibleArea | null {
    return this.#bounds('.xlsx-formula-outline--hover');
  }

  #bounds(selector: string): VisibleArea | null {
    const parts = this.#layer?.querySelectorAll(selector) ?? [];
    const boxes = [...parts].map((el) => el.getBoundingClientRect());
    if (boxes.length === 0) return null;
    return {
      left: Math.min(...boxes.map((b) => b.left)),
      top: Math.min(...boxes.map((b) => b.top)),
      right: Math.max(...boxes.map((b) => b.right)),
      bottom: Math.max(...boxes.map((b) => b.bottom)),
    };
  }

  /** Remove every outline: the edit closed, or no workbook is shown. */
  clear(): void {
    const stage = this.#layer?.parentElement;
    if (stage) showEdgeCursor(stage, null);
    this.#layer?.remove();
    this.#layer = null;
    this.#layerStyle = '';
    this.#parts = [];
  }

  #draw({ stage, box }: PaintedGrid, parts: readonly Part[]): void {
    if (this.#layer?.parentNode !== stage) this.clear();
    // The document of the stage at this time: the host can move the editor to another window.
    const doc = stage.ownerDocument;
    let layer = this.#layer;
    if (!layer) {
      layer = doc.createElement('div');
      layer.className = `xlsx-formula-outlines${this.#quiet ? ' xlsx-formula-outlines--stored' : ''}`;
      layer.setAttribute('aria-hidden', 'true');
      const overlay = [...stage.children].find((el) => el.classList.contains('xlsx-overlay'));
      if (!overlay) stage.append(layer);
      else if (this.#quiet) overlay.before(layer);
      else overlay.after(layer);
      this.#layer = layer;
    }
    const { headWidth, headHeight } = box;
    const style = placeStyle(headWidth, headHeight, box.width - headWidth, box.height - headHeight);
    if (style !== this.#layerStyle) layer.style.cssText = style;
    this.#layerStyle = style;
    while (layer.childElementCount > parts.length) layer.lastElementChild!.remove();
    for (const [i, part] of parts.entries()) {
      let el = layer.children[i] as HTMLElement | undefined;
      const before = el ? this.#parts[i] : undefined;
      if (!el) {
        el = doc.createElement('div');
        layer.append(el);
      }
      if (part.className !== before?.className) el.className = part.className;
      if (part.style !== before?.style) el.style.cssText = part.style;
    }
    this.#parts = parts;
  }
}
