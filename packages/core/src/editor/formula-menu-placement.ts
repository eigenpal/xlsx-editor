// Place the formula popup within the visible area. Keep the current pick in view.
// See the position and clipping cases in __tests__/formula-menu.test.ts.

import { visibleArea, type VisibleArea } from './host-frame.ts';

export const MARGIN = 8;
const GAP = 4;
/** Room for the next characters between the formula and its help. */
const TYPING_ROOM = 24;

/** Arrow keys wrap. A page move keeps one row of context even if signatures wrap. */
export function nextChoice(
  rows: readonly HTMLElement[],
  active: number,
  by: 1 | -1 | 'PageUp' | 'PageDown',
  list: HTMLElement
): number {
  if (!rows.length) return -1;
  if (typeof by === 'number') {
    const from = active < 0 && by < 0 ? 0 : active;
    return (from + by + rows.length) % rows.length;
  }
  const direction = by === 'PageUp' ? -1 : 1;
  if (active < 0) return direction < 0 ? rows.length - 1 : 0;
  const origin = rows[active]!;
  const edge = direction > 0 ? origin.offsetTop : origin.offsetTop + origin.offsetHeight;
  let index = active;
  for (let i = active + direction; i >= 0 && i < rows.length; i += direction) {
    const next = rows[i]!;
    const end = direction > 0 ? next.offsetTop + next.offsetHeight : next.offsetTop;
    if (index !== active && Math.abs(end - edge) > list.clientHeight) break;
    index = i;
  }
  return index;
}

/** Scroll only the list. If a whole signature is too tall, show the function name. */
export function revealChoice(list: HTMLElement, row: HTMLElement | undefined): void {
  if (!row) return;
  const room = list.clientHeight;
  if (!room) return;
  const top = row.offsetTop;
  const height = row.offsetHeight;
  if (top < list.scrollTop || height > room) list.scrollTop = top;
  else if (top + height > list.scrollTop + room) list.scrollTop = top + height - room;
}

/**
 * Let a short total wrap beside the numbers that it adds. On a very short
 * screen keep a full line if possible. See __tests__/formula-menu.test.ts.
 */
export function totalWidth(anchor: VisibleArea, area: VisibleArea, scale: number): number {
  const room = Math.max(area.right - anchor.right, anchor.left - area.left) - GAP - MARGIN;
  const width = Math.floor(room / scale);
  return width >= 170 && area.bottom - area.top >= 120 ? width : Infinity;
}

/** The part that two areas share. Its size is negative or zero when they share none. */
export const shared = (a: VisibleArea, b: VisibleArea): VisibleArea => ({
  left: Math.max(a.left, b.left),
  top: Math.max(a.top, b.top),
  right: Math.min(a.right, b.right),
  bottom: Math.min(a.bottom, b.bottom),
});

/** Where the popup of a cell stands: at the cell, or past the cell and the picked cells. */
export type MenuSide = 'right' | 'left' | 'below' | 'above' | 'under' | 'over';

/** A place of the popup, in window px. */
export interface MenuPlace {
  readonly left: number;
  readonly top: number;
  readonly maxHeight: number;
  /** The side that keeps the picked cells clear. */
  readonly side?: MenuSide;
}

/** What a place of the popup depends on, in window px. */
interface PlaceInput {
  readonly anchor: VisibleArea;
  readonly area: VisibleArea;
  readonly width: number;
  readonly height: number;
  readonly rtl: boolean;
  readonly position?: 'cell' | 'bar' | 'bar-hint';
  /** For `bar-hint`: the length that the formula takes from the start edge of the field. */
  readonly used?: number;
  /** Cells to keep free for a pick, or the amount column offered in the formula bar. */
  readonly clear?: VisibleArea | null;
  readonly side?: MenuSide | undefined;
}

/**
 * The first place around the cell `anchor` that leaves the picked cells `clear` free, or undefined.
 * With no such place at the cell, the popup goes past the picked cells, and moves as they grow.
 * The side of the last place comes first, so the popup does not move with each key.
 */
function clearPlace(
  { anchor, area, width, height, rtl, side }: PlaceInput,
  clear: VisibleArea
): MenuPlace | undefined {
  const start = rtl ? anchor.right - width : anchor.left;
  const across = Math.max(area.left + MARGIN, Math.min(start, area.right - MARGIN - width));
  const down = Math.max(area.top + MARGIN, Math.min(anchor.top, area.bottom - MARGIN - height));
  const maxHeight = Math.max(0, area.bottom - area.top - 2 * MARGIN);
  const right: MenuPlace = { side: 'right', left: anchor.right + GAP, top: down, maxHeight };
  const left: MenuPlace = { side: 'left', left: anchor.left - GAP - width, top: down, maxHeight };
  const places: MenuPlace[] = [
    ...(rtl ? [left, right] : [right, left]),
    { side: 'below', left: across, top: anchor.bottom + GAP, maxHeight },
    { side: 'above', left: across, top: anchor.top - GAP - height, maxHeight },
    {
      side: 'under',
      left: across,
      top: Math.max(anchor.bottom, clear.bottom) + GAP,
      maxHeight,
    },
    {
      side: 'over',
      left: across,
      top: Math.min(anchor.top, clear.top) - GAP - height,
      maxHeight,
    },
  ];
  const free = ({ left: x, top: y }: MenuPlace): boolean => {
    const over = shared(clear, { left: x, top: y, right: x + width, bottom: y + height });
    return (
      x >= area.left + MARGIN &&
      x + width <= area.right - MARGIN &&
      y >= area.top + MARGIN &&
      y + height <= area.bottom - MARGIN &&
      (over.right <= over.left || over.bottom <= over.top)
    );
  };
  return places.find((place) => place.side === side && free(place)) ?? places.find(free);
}

/**
 * Keep the input column clear for range selection when the menu fits beside the cell.
 * Put argument help of the formula bar in the free end of the field, or below that end.
 * Otherwise use the space below or above the field. With `clear`, take a place that leaves those
 * cells free, when there is one. All distances are in window px. @internal
 */
export function formulaMenuPlacement(input: PlaceInput): MenuPlace {
  const { anchor, area, width, height } = input;
  if (input.position === 'cell') {
    const free = input.clear && clearPlace(input, input.clear);
    if (free) return free;
    const right = anchor.right + GAP;
    const left = anchor.left - GAP - width;
    const fitsRight = right + width <= area.right - MARGIN;
    const fitsLeft = left >= area.left + MARGIN;
    if (fitsRight || fitsLeft) {
      return {
        left: fitsRight && (!input.rtl || !fitsLeft) ? right : left,
        top: Math.max(area.top + MARGIN, Math.min(anchor.top, area.bottom - MARGIN - height)),
        maxHeight: Math.max(0, area.bottom - area.top - 2 * MARGIN),
      };
    }
  }
  const hint = input.position === 'bar-hint';
  const tall = anchor.bottom - anchor.top;
  const free = anchor.right - anchor.left - (input.used ?? Infinity) - TYPING_ROOM - GAP;
  // The help is at the end of the field, away from the start of the formula.
  if (hint && width <= free && height <= tall) {
    return {
      left: input.rtl ? anchor.left + GAP : anchor.right - GAP - width,
      top: anchor.top + (tall - height) / 2,
      maxHeight: tall,
    };
  }
  const below = area.bottom - MARGIN - anchor.bottom - GAP;
  const above = anchor.top - GAP - area.top - MARGIN;
  const up = height > below && above > below;
  const maxHeight = Math.max(0, up ? above : below);
  const start = input.rtl !== hint ? anchor.right - width : anchor.left;
  const at = {
    left: Math.max(area.left + MARGIN, Math.min(start, area.right - MARGIN - width)),
    top: up ? anchor.top - GAP - Math.min(height, maxHeight) : anchor.bottom + GAP,
    maxHeight,
  };
  if (!input.clear || input.position === 'cell' || up) return at;
  // A range offered from the bar can start far from the bar. Leave its first
  // and last cells free for a drag. See the amount cases in formula-menu.test.ts.
  const column = input.clear;
  const overlap = shared(column, {
    ...at,
    right: at.left + width,
    bottom: at.top + Math.min(height, maxHeight),
  });
  if (overlap.right <= overlap.left || overlap.bottom <= overlap.top) return at;
  const left = column.left - GAP - width;
  const right = column.right + GAP;
  if (left >= area.left + MARGIN) return { ...at, left };
  if (right + width <= area.right - MARGIN) return { ...at, left: right };
  const top = column.bottom + GAP;
  const room = area.bottom - MARGIN - top;
  return room >= height ? { ...at, top, maxHeight: room } : at;
}

// Only the standard layout reserves space for messages when there is no message.
export function hintStrip(grid?: HTMLElement): Element | undefined {
  const strip = grid?.closest('.xlsx-canvas')?.nextElementSibling;
  return strip?.classList.contains('xlsx-status-strip') ? strip : undefined;
}

/** Keep the column headings visible during a range pick in a narrow formula bar. */
export function stripPlace(
  grid: HTMLElement | undefined,
  bounds: DOMRect,
  area: VisibleArea,
  panel: DOMRect
): MenuPlace | undefined {
  const strip = hintStrip(grid);
  if (!strip || strip.hasAttribute('data-open') || strip.hasAttribute('data-cut')) return;
  for (const child of strip.children) {
    if (child.hasAttribute('hidden')) continue;
    if (!child.classList.contains('xlsx-notice') || child.hasChildNodes()) return;
  }
  const free = shared(shared(strip.getBoundingClientRect(), visibleArea(strip)), area);
  const top = Math.max(bounds.bottom, free.top);
  const height = free.bottom - top;
  if (height < panel.height || free.right - free.left < panel.width) return;
  return {
    left: free.left + (free.right - free.left - panel.width) / 2,
    top: top + (height - panel.height) / 2,
    maxHeight: height,
  };
}
