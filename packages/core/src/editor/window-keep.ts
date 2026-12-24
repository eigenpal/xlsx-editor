// The active cell stays in a grid window that gets smaller, as when a panel narrows or a phone
// turns. The paint before the change showed the cell; the next one moves the body only as far as
// it must to show the cell again, on the axis that shrank. An open edit is on the active cell. Its
// field can be larger than the cell, so the field stays in the window too, as far as it fits. The
// body also moves when the text of the edit grows past the end of the window.
//
// A selection that grows moves its other corner, not the active cell, and can make the grid
// shorter: its totals can take a row of the footer. So the moving corner stays in the window
// first, and the active cell too when both fit (`movingCorner`). While a pointer drags a
// selection, room that the footer takes from the end of the window waits for the release: a scroll
// under a pointer that holds still would put another cell there, and each small move would select
// more cells. The scroll that shows a new cell of the drag uses the window before the change too
// (`scrollViewToShow`), so a drag selects the same cells as in a grid that keeps its size.
//
// Room that content above the grid takes does not wait (`heldClient`). The grid then starts lower,
// and its end stays where it was, so cells near the end go out of the window. The drag keeps its
// row while the grid moves (`grid-motion.ts`), so a scroll shows that row again and selects no
// other. A pointer past the end of the window scrolls on, as before the change.
//
// The cell is `x:selection/@activeCell` (`CT_Selection`, ECMA-376 Part 1, 18.3.1.78), with its
// merged range (`x:mergeCell`, `CT_MergeCell`, 18.3.1.54), and the corner is one of its `@sqref`
// (`ST_Sqref`, 18.18.76). A cell in a frozen pane (`x:pane`, `CT_Pane`,
// 18.3.1.66) never scrolls. The standard does not say how a window follows its size.

import type { GridPoint, GridRange, GridSelection } from '../contracts/index.ts';
import type { AxisIndex, FrozenPanes, SheetGeometry } from '../layout/index.ts';
import { frozenSpan, type FrozenSpan } from '../layout/panes.ts';
import { inRange, selectCell, type Merges } from './selection.ts';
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
  /** A drag holds the last window: the next paint after it can move the scroll (`noteWindow`). */
  held?: boolean;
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

/** The selection of a view, its moving corner, and the last cell that the editor scrolled to. */
interface LedView {
  readonly selection: GridSelection;
  readonly focus: GridPoint;
  readonly revealed?: GridPoint | undefined;
}

/**
 * The cell that a smaller window keeps first: the moving corner of an extended selection, or the
 * active cell. The active cell leads when the corner is on it, or when the last cell that the
 * editor scrolled to (`revealed`) is the active cell, as after Enter or Tab in a range, an undo, or
 * a typed reference. A corner out of the selection counts for nothing.
 */
export function leadingCell({ focus, revealed, selection }: LedView): GridPoint {
  const { active, range } = selection;
  const moved = revealed?.row === active.row && revealed.col === active.col;
  return moved || !inRange(range, focus) ? active : focus;
}

/** The range of the moving corner, its cell or merged range, or null when the active cell leads. */
export function movingCorner(view: LedView, merges: Merges): GridRange | null {
  const { active, sheetIndex } = view.selection;
  const lead = leadingCell(view);
  if (lead.row === active.row && lead.col === active.col) return null;
  return selectCell(sheetIndex, lead, merges).range;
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
  // An edit in the body can return after a scroll only if the frozen pane leaves it room.
  // x:pane (CT_Pane, ECMA-376 Part 1, 18.3.1.66). See formula-stand-in.test.ts.
  const { columns, rows } = map.geometry;
  const cols = frozenSpan(map.frozen, 'cols');
  const lines = frozenSpan(map.frozen, 'rows');
  const bodyX = range.start.col >= cols.end;
  const bodyY = range.start.row >= lines.end;
  const left = bodyX ? columns.offsetOf(cols.end) - columns.offsetOf(cols.first) : 0;
  const top = bodyY ? rows.offsetOf(lines.end) - rows.offsetOf(lines.first) : 0;
  return {
    width: map.width - at.x,
    height: map.height - at.y,
    moreX: bodyX && at.x > left + 0.5,
    moreY: bodyY && at.y > top + 0.5,
    covered: (left > 0 && left >= map.width) || (top > 0 && top >= map.height),
  };
}

/** One cell that `keptScroll` keeps on one axis. */
interface Kept {
  /** The first and the last line of the cell. */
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

/** The scroll of one axis that keeps each of `cells`: a later one never hides an earlier one. */
function keptScrolls(
  axis: AxisIndex,
  band: FrozenSpan,
  scroll: number,
  room: number,
  cells: readonly Kept[]
): number {
  let next = scroll;
  let most = Infinity;
  for (const cell of cells) {
    next = Math.max(next, Math.min(keptScroll(axis, band, next, room, cell), most));
    const start = axis.offsetOf(cell.first) - axis.offsetOf(band.end);
    if (cell.first >= band.end) most = Math.min(most, Math.max(next, start));
  }
  return next;
}

/**
 * Keeps `active`, and the `field` of an open edit in it, in the window of `view` for one paint.
 * With no open edit, the range that `corner` gives (`movingCorner`) comes before the active cell.
 * Null when the container is not smaller than at the last paint of the sheet, and the text of the
 * edit needs no more room: such a paint costs a few comparisons.
 *
 * The function moves the scroll of `view` for a grid area of `width` by `height` points, and
 * returns whether it did. Its first call decides whether the last window showed each cell, at the
 * scroll of now: a cell that the user scrolled away from stays away. Later calls, with a newer
 * geometry or a wider row heading, move the scroll again only when the cell needs it.
 */
export function windowKeeper(
  view: KeptView,
  active: GridRange,
  client: { readonly width: number; readonly height: number },
  scale: number,
  field?: EditField | null,
  corner?: () => GridRange | null
): ((map: SheetMap, width: number, height: number) => boolean) | null {
  const { x, y } = view.painted ?? {};
  if (!x || !y || view.pendingTopLeft) return null;
  const narrower = client.width < x.client;
  const shorter = client.height < y.client;
  const moveX = narrower || !!field?.grown.x;
  const moveY = shorter || !!field?.grown.y;
  if (!moveX && !moveY) return null;
  const first = field ? null : corner?.();
  const cells = first ? [first, active] : [active];
  const across = ({ start, end }: GridRange): Kept => ({
    first: start.col,
    last: end.col,
    field: field ? field.naturalWidth / scale : 0,
    smaller: narrower,
  });
  const down = ({ start, end }: GridRange): Kept => ({
    first: start.row,
    last: end.row,
    field: field ? field.naturalHeight / scale : 0,
    smaller: shorter,
  });
  let shown: readonly GridRange[] | undefined;
  return ({ geometry, frozen }, width, height) => {
    const { columns, rows } = geometry;
    const cols = frozenSpan(frozen, 'cols');
    const lines = frozenSpan(frozen, 'rows');
    // The container rounds its scroll, which can leave less than half a pixel of a cell.
    const some = (spans: readonly [number, number][]) =>
      spans.some(([from, to]) => (to - from) * scale > 0.5);
    shown ??= cells.filter(
      ({ start, end }) =>
        some(axisSpans(columns, cols, view.scrollX, x.size, start.col, end.col)) &&
        some(axisSpans(rows, lines, view.scrollY, y.size, start.row, end.row))
    );
    if (shown.length === 0) return false;
    const before = [view.scrollX, view.scrollY];
    if (moveX) {
      const room = bodyRoom(columns, cols, width);
      view.scrollX = keptScrolls(columns, cols, view.scrollX, room, shown.map(across));
    }
    if (moveY) {
      const room = bodyRoom(rows, lines, height);
      view.scrollY = keptScrolls(rows, lines, view.scrollY, room, shown.map(down));
    }
    return view.scrollX !== before[0] || view.scrollY !== before[1];
  };
}

/**
 * The size of the scroll container that a selection drag keeps, in CSS pixels: up to where the
 * window ended at the last paint. The grid moved by `moved` since then, so the start of the window
 * took that much of it. `held` says that the container is smaller than this size. A container
 * rounds its size, so less than one pixel counts for nothing.
 */
export function heldClient(
  { painted }: Pick<KeptView, 'painted'>,
  client: { readonly width: number; readonly height: number },
  moved: { readonly x: number; readonly y: number }
): { readonly width: number; readonly height: number; readonly held: boolean } {
  const keep = (last: AxisWindow | undefined, now: number, by: number) => {
    const size = last ? last.client - Math.max(0, by) : now;
    return size - now < 1 ? now : size;
  };
  const width = keep(painted?.x, client.width, moved.x);
  const height = keep(painted?.y, client.height, moved.y);
  return { width, height, held: width > client.width || height > client.height };
}

/**
 * Note the window of a paint. An axis with no room for the body keeps the window before it: a
 * hidden container has no size, and the cell comes back when it shows again. During a selection
 * drag, the window is the one that the drag keeps (`heldClient`). `view.held` says that it is larger
 * than the container: the first paint after the drag then keeps what that window showed.
 */
export function noteWindow(
  view: KeptView,
  { geometry, frozen }: SheetMap,
  client: { readonly width: number; readonly height: number },
  width: number,
  height: number,
  held = false
): void {
  if (view.pendingTopLeft) return;
  const { x, y } = view.painted ?? {};
  const wide = bodyRoom(geometry.columns, frozenSpan(frozen, 'cols'), width) > 0;
  const high = bodyRoom(geometry.rows, frozenSpan(frozen, 'rows'), height) > 0;
  view.held = held;
  view.painted = {
    x: wide ? { client: client.width, size: width } : x,
    y: high ? { client: client.height, size: height } : y,
  };
}
