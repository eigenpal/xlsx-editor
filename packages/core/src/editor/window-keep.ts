// The active cell stays in a grid window that gets smaller, as when a panel narrows or a phone
// turns. The paint before the change showed the cell; the next one moves the body only as far as
// it must to show the cell again, on the axis that shrank. An open edit is on the active cell. Its
// field can be larger than the cell, so the field stays in the window too, as far as it fits. The
// body also moves when the text of the edit grows past the end of the window.
//
// The cell is `x:selection/@activeCell` (`CT_Selection`, ECMA-376 Part 1, 18.3.1.78), with its
// merged range (`x:mergeCell`, `CT_MergeCell`, 18.3.1.54). A cell in a frozen pane (`x:pane`, `CT_Pane`,
// 18.3.1.66) never scrolls. The standard does not say how a window follows its size.

import type { GridRange } from '../contracts/index.ts';
import type { AxisIndex, FrozenPanes, SheetGeometry } from '../layout/index.ts';
import { frozenSpan, type FrozenSpan } from '../layout/panes.ts';
import { axisSpans, type ViewState } from './view-map.ts';

/** The size of the grid area on one axis at a paint. */
interface AxisWindow {
  /** The size of the scroll container, in CSS pixels. */
  readonly client: number;
  /** The size of the grid area, without the headings, in points. */
  readonly size: number;
}

/** The last window of a sheet that had room for its body, on each axis. */
export interface PaintedWindow {
  readonly x?: AxisWindow | undefined;
  readonly y?: AxisWindow | undefined;
}

/** What the keeper reads and moves: the scroll of the body, in points, and its last window. */
export interface KeptView {
  scrollX: number;
  scrollY: number;
  readonly pendingTopLeft: unknown;
  painted?: PaintedWindow;
}

/** A sheet as a layout maps it. */
export interface SheetMap {
  readonly geometry: SheetGeometry;
  readonly frozen: FrozenPanes;
}

/**
 * The field of an open edit, in CSS pixels, at the size that shows its whole text. Reading a size
 * can lay out the page.
 */
export interface EditField {
  readonly naturalWidth: number;
  readonly naturalHeight: number;
  /** The axes on which the text needs more room than the window gave the field. */
  readonly grown: { readonly x: boolean; readonly y: boolean };
}

/** The room of the body past the frozen band, in points. */
const bodyRoom = (axis: AxisIndex, band: FrozenSpan, size: number): number =>
  size - (axis.offsetOf(band.end) - axis.offsetOf(band.first));

/**
 * The room for a field that starts at the start of `range`, in points: from there to the end of
 * the window. `moreX` and `moreY` say that a scroll of the body can give more: the range starts
 * in the body, past its first edge. A frozen cell never scrolls.
 */
export function fieldRoom(map: ViewState, range: GridRange, at: { x: number; y: number }) {
  const past = (axis: AxisIndex, band: FrozenSpan, first: number, from: number) =>
    first >= band.end && from > axis.offsetOf(band.end) - axis.offsetOf(band.first) + 0.5;
  const { columns, rows } = map.geometry;
  return {
    width: map.width - at.x,
    height: map.height - at.y,
    moreX: past(columns, frozenSpan(map.frozen, 'cols'), range.start.col, at.x),
    moreY: past(rows, frozenSpan(map.frozen, 'rows'), range.start.row, at.y),
  };
}

/** What `keptScroll` keeps on one axis. */
interface Kept {
  /** The first and the last line of the active cell. */
  readonly first: number;
  readonly last: number;
  /** The points of an open edit from the first line, or 0 with no edit. */
  readonly field: number;
  /** The window is smaller: the whole cell counts too, not only the text of the edit. */
  readonly smaller: boolean;
}

/**
 * The scroll of one axis that keeps a cell and its edit in a body of `room` points. A field that
 * does not fit takes the whole room. A range that does not fit keeps its first line that shows. A
 * range that starts before the window already fills what the smaller window shows of it, so the
 * scroll stays.
 */
function keptScroll(
  axis: AxisIndex,
  band: FrozenSpan,
  scroll: number,
  room: number,
  { first, last, field, smaller }: Kept
): number {
  if (first < band.end || room <= 0) return scroll;
  const at = axis.offsetOf(first);
  const start = at - axis.offsetOf(band.end);
  if (start < scroll) return scroll;
  const size = smaller ? axis.offsetOf(last + 1) - at : 0;
  const shown = field > 0 ? Math.min(Math.max(size, field), room) : size;
  // A hidden first line has no size: `indexAt` gives the first line that has one.
  const end = start + (shown <= room ? shown : axis.offsetOf(axis.indexAt(at) + 1) - at);
  if (end <= scroll + room) return scroll;
  // The container stops at the end of the sheet, so a later scroll event would take back more.
  const most = axis.offsetOf(axis.count) - axis.offsetOf(band.end) - room;
  return Math.max(scroll, Math.min(start, end - room, most));
}

/**
 * Keeps `active`, and the `field` of an open edit in it, in the window of `view` for one paint.
 * Null when the container is not smaller than at the last paint of the sheet, and the text of the
 * edit needs no more room: such a paint costs a few comparisons.
 *
 * The function moves the scroll of `view` for a grid area of `width` by `height` points, and
 * returns whether it did. Its first call decides whether the last window showed the cell, at the
 * scroll of now: a cell that the user scrolled away from stays away. Later calls, with a newer
 * geometry or a wider row heading, move the scroll again only when the cell needs it.
 */
export function windowKeeper(
  view: KeptView,
  active: GridRange,
  client: { readonly width: number; readonly height: number },
  scale: number,
  field?: EditField | null
): ((map: SheetMap, width: number, height: number) => boolean) | null {
  const { x, y } = view.painted ?? {};
  if (!x || !y || view.pendingTopLeft) return null;
  const narrower = client.width < x.client;
  const shorter = client.height < y.client;
  const moveX = narrower || !!field?.grown.x;
  const moveY = shorter || !!field?.grown.y;
  if (!moveX && !moveY) return null;
  const { start, end } = active;
  const across: Kept = {
    first: start.col,
    last: end.col,
    field: moveX && field ? field.naturalWidth / scale : 0,
    smaller: narrower,
  };
  const down: Kept = {
    first: start.row,
    last: end.row,
    field: moveY && field ? field.naturalHeight / scale : 0,
    smaller: shorter,
  };
  let shown: boolean | undefined;
  return ({ geometry, frozen }, width, height) => {
    const { columns, rows } = geometry;
    const cols = frozenSpan(frozen, 'cols');
    const lines = frozenSpan(frozen, 'rows');
    // The container rounds its scroll, which can leave less than half a pixel of a cell.
    const some = (spans: readonly [number, number][]) =>
      spans.some(([from, to]) => (to - from) * scale > 0.5);
    shown ??=
      some(axisSpans(columns, cols, view.scrollX, x.size, start.col, end.col)) &&
      some(axisSpans(rows, lines, view.scrollY, y.size, start.row, end.row));
    if (!shown) return false;
    const before = [view.scrollX, view.scrollY];
    if (moveX) {
      const room = bodyRoom(columns, cols, width);
      view.scrollX = keptScroll(columns, cols, view.scrollX, room, across);
    }
    if (moveY) {
      const room = bodyRoom(rows, lines, height);
      view.scrollY = keptScroll(rows, lines, view.scrollY, room, down);
    }
    return view.scrollX !== before[0] || view.scrollY !== before[1];
  };
}

/**
 * Note the window of a paint. An axis with no room for the body keeps the window before it: a
 * hidden container has no size, and the cell comes back when it shows again.
 */
export function noteWindow(
  view: KeptView,
  { geometry, frozen }: SheetMap,
  client: { readonly width: number; readonly height: number },
  width: number,
  height: number
): void {
  if (view.pendingTopLeft) return;
  const { x, y } = view.painted ?? {};
  const wide = bodyRoom(geometry.columns, frozenSpan(frozen, 'cols'), width) > 0;
  const high = bodyRoom(geometry.rows, frozenSpan(frozen, 'rows'), height) > 0;
  view.painted = {
    x: wide ? { client: client.width, size: width } : x,
    y: high ? { client: client.height, size: height } : y,
  };
}
