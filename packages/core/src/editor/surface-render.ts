// The grid surface of `xlsx-editor.ts`, DOM side. One paint runs in two steps: the layout of
// the visible window, with a row heading wide enough for its last row, and the paint of that
// window into the stage (the canvas, its accessible rows, the headings, and the selection). The
// editor keeps the view state; these functions read it and change only the scroll of a pending
// top-left cell. `bindSurface` listens to the input events of a mounted surface.

import type { GridPoint, GridRange, GridSelection } from '../contracts/index.ts';
import type { XlsxPackage } from '../store/index.ts';
import type { NumberLocale } from '../cascade/index.ts';
import {
  type GridProfile,
  layoutSheet,
  type SheetLayout,
  type TextMeasurer,
} from '../layout/index.ts';
import {
  accessibleGrid,
  paintSheet,
  type AccessibleGridLabels,
  type PictureStore,
} from '../output/index.ts';
import { hostTimers, hostWindowOf } from './host-realm.ts';
import { TaskMark } from './task-mark.ts';
import type { SheetOpening } from './sheet-opening.ts';
import { staleWindow, type StaleCell } from './stale-cells.ts';
import {
  drawHeadings,
  drawSelection,
  rowHeadWidth,
  showExitCue,
  listener,
  type StageBox,
  type SurfaceElements,
} from './grid-surface.ts';
import type { CellEditMode } from './cell-editor.ts';
import type { EditorTranslate } from './cell-input.ts';
import { clipboardHandlers, type ClipboardEventHost } from './clipboard-events.ts';
import { formulaDraftOf } from './formula-binding.ts';
import type { GridPointer } from './grid-pointer.ts';
import type { LiveAnnouncer } from './live-announcer.ts';
import { handleGridKey, type GridKeyHost } from './grid-keys.ts';
import { GridExit } from './grid-exit.ts';
import { bindGridContextMenu, type GridContextMenuInput } from './grid-context-menu.ts';
import { bindStripDetails } from './strip-details.ts';
import { bindStripPress } from './strip-press.ts';
import { resultScrollY, scrollToTopLeft, viewStateOf, type ViewState } from './view-map.ts';
import {
  heldClient,
  leadingCell,
  movingCorner,
  noteWindow,
  windowKeeper,
  type EditField,
  type PaintedWindow,
} from './window-keep.ts';
import type { Merges } from './selection.ts';
import { editorCommand } from './command-boundary.ts';
import { releaseEditField } from './edit-field.ts';
import type { XlsxEditorInstance } from './xlsx-editor.ts';

/** The words that the accessible rows of the grid add to a cell text, from the catalog. */
export function accessibleLabels(t: EditorTranslate): AccessibleGridLabels {
  return {
    staleCell: (text) => t('grid.staleResult', { text }),
    staleNoResult: t('grid.staleNoResult'),
  };
}

/** The view state of one sheet. It holds zoom, scroll in points, and selection. */
export interface SheetView {
  zoom: number;
  scrollX: number;
  scrollY: number;
  selection: GridSelection;
  /** The moving corner of an extended selection. */
  focus: GridPoint;
  headings: boolean;
  /** The opening scroll is applied at the first paint. */
  pendingTopLeft: GridPoint | null;
  /** The previous paint fitted the rows of a connected view. */
  fittedResults?: boolean;
  /** The window of the last paint, so a smaller one keeps the active cell (`window-keep.ts`). */
  painted?: PaintedWindow;
  /** A selection drag holds `painted` at a larger window (`heldClient`). */
  held?: boolean;
  /** The last cell that the editor scrolled to for this selection (`movingCorner`). */
  revealed?: GridPoint | undefined;
}

/** The view of a sheet when it first shows: what the file states, and its first selection. */
export function openingView(opening: SheetOpening, selection: GridSelection): SheetView {
  const { topLeft } = opening;
  return {
    zoom: opening.zoom,
    scrollX: 0,
    scrollY: 0,
    selection,
    focus: selection.active,
    headings: opening.headings,
    pendingTopLeft: topLeft.row > 0 || topLeft.col > 0 ? topLeft : null,
  };
}

/** What `layoutWindow` reads besides the view. */
export interface WindowInput {
  readonly pkg: XlsxPackage;
  readonly sheetName: string;
  /** The layout of the previous paint, for a pending top-left cell. */
  readonly previous: SheetLayout | null;
  /** The connected status can change the grid height in the same frame as the results. */
  readonly connectedBox?: StageBox | null;
  /** The editor has a connected session, also while the grid shows the stored results. */
  readonly connected?: boolean;
  readonly resultAt?: import('../layout/formula-result.ts').FormulaResultReader | undefined;
  /** The row heading width of the previous paint. */
  readonly headWidth: number | undefined;
  /** The size of the scroll container, in CSS pixels. */
  readonly width: number;
  readonly height: number;
  /** The range of the active cell: its merged range, or the cell. */
  readonly active: GridRange;
  /** The field of an open edit in the active cell. */
  readonly field?: EditField | null;
  /** The merged ranges of the sheet, read only in a smaller window. */
  readonly merges?: () => Merges;
  /**
   * How far the grid moved in the window since the last paint, in CSS pixels, while a pointer drags
   * a selection: a smaller window can wait for the end of the drag (`heldClient`). Null with no drag.
   */
  readonly drag?: { readonly x: number; readonly y: number } | null;
  /** A pointer or an arrow key picks a formula reference. Only the picked range can scroll the grid. */
  readonly pointing?: boolean;
  readonly measurer: TextMeasurer;
  readonly profile: GridProfile;
  readonly locale: NumberLocale;
}

/**
 * Lay out the window of `view`. A second pass runs when the last shown row needs a wider row
 * heading. A pending top-left cell sets the scroll of `view` from the previous layout. A window
 * smaller than at the last paint keeps the moving corner and the active cell that it showed
 * (`windowKeeper`), before the layout, so a resize lays out no more than another paint. `map` is
 * the view of the grid area, without the headings.
 * `stale`
 * lists the shown cells to mark. It is empty while a connected session supplies the results,
 * because its own notices state what each result waits for.
 */
export function layoutWindow(
  view: SheetView,
  input: WindowInput
): {
  readonly layout: SheetLayout;
  readonly box: StageBox;
  readonly map: ViewState;
  readonly stale: readonly StaleCell[];
} | null {
  const { zoom } = view;
  const scale = input.profile.pixelsPerInch / 72;
  const { width, height } = input;
  const headHeight = view.headings ? Math.round(20 * zoom) : 0;
  let headWidth = view.headings ? (input.headWidth ?? rowHeadWidth(0, zoom)) : 0;
  let previous = input.previous;
  let layout: SheetLayout | undefined;
  // At most one extra pass for a result height change, before sizing the headings.
  const fitting = !!input.resultAt?.rows;
  const prior = input.connectedBox;
  const resized = !!prior && prior.height !== height && !input.drag && !input.pointing;
  const adjust = fitting || view.fittedResults || resized;
  const corner = () => movingCorner(view, input.merges?.() ?? []);
  const kept = input.drag ? heldClient(view, input, input.drag) : { width, height, held: false };
  // The room that a drag holds past the container, in points.
  const [moreW, moreH] = [(kept.width - width) / scale, (kept.height - height) / scale];
  // A drag selects cells: it has no text that needs room.
  const field = input.drag ? null : input.field;
  const keep = input.pointing ? null : windowKeeper(view, input.active, kept, scale, field, corner);
  let headings = 0;
  for (let pass = 0; pass < 3; pass += 1) {
    const gridW = Math.max(0, width - headWidth) / scale;
    const gridH = Math.max(0, height - headHeight) / scale;
    if (view.pendingTopLeft && previous) {
      const at = scrollToTopLeft(previous.geometry, previous.frozen, view.pendingTopLeft);
      [view.scrollX, view.scrollY, view.pendingTopLeft] = [at.x, at.y, null];
    }
    if (previous?.sheet === input.sheetName) keep?.(previous, gridW + moreW, gridH + moreH);
    layout = layoutSheet(
      input.pkg,
      input.sheetName,
      { width: gridW, height: gridH, scrollX: view.scrollX, scrollY: view.scrollY },
      {
        measurer: input.measurer,
        profile: input.profile,
        locale: input.locale,
        resultAt: input.resultAt,
      }
    );
    if (!layout) return null;
    view.fittedResults = fitting;
    if (
      pass === 0 &&
      adjust &&
      previous?.sheet === layout.sheet &&
      (previous.geometry.rows !== layout.geometry.rows || resized)
    ) {
      const oldWidth = prior ? (prior.width - prior.headWidth) / prior.scale : gridW;
      const oldHeight = prior ? (prior.height - prior.headHeight) / prior.scale : gridH;
      const before = viewStateOf(previous, view, oldWidth, oldHeight);
      const after = viewStateOf(layout, view, gridW, gridH);
      const y = resultScrollY(before, after, leadingCell(view));
      if (y !== view.scrollY) {
        view.scrollY = y;
        previous = layout;
        continue;
      }
    }
    previous = layout;
    // An edit since the last paint can move the cell: its new geometry decides.
    if (pass === 0 && keep?.(layout, gridW + moreW, gridH + moreH)) continue;
    if (!view.headings || ++headings >= 2) break;
    let lastRow = 0;
    for (const p of layout.panes) for (const r of p.rows) lastRow = Math.max(lastRow, r.index);
    const need = rowHeadWidth(lastRow, zoom);
    if (need === headWidth) break;
    headWidth = need;
  }
  if (!layout) return null;
  const gridW = Math.max(0, width - headWidth) / scale;
  const gridH = Math.max(0, height - headHeight) / scale;
  noteWindow(view, layout, kept, gridW + moreW, gridH + moreH, kept.held);
  const map = viewStateOf(layout, view, gridW, gridH);
  const box = { scale, headWidth, headHeight, width, height };
  return input.resultAt
    ? { layout, box, map, stale: [] }
    : { ...staleWindow(input.pkg, layout, input.connected), box, map };
}

/** What `paintWindow` draws besides the layout. */
export interface WindowPaint {
  readonly box: StageBox;
  /** The view of the grid area, without the headings. */
  readonly map: ViewState;
  readonly pictures: PictureStore;
  readonly labels: AccessibleGridLabels;
  /** Every range of the selection, in the order of selection (`selectionRanges`). */
  readonly selection: readonly GridRange[];
  /** The range of the active cell: its merged range, or the cell. */
  readonly active: GridRange;
  /** The source range of a pending copy or cut on this sheet, or null. */
  readonly pending: GridRange | null;
  /** The shown cells whose stored result can be out of date (`staleWindow`). */
  readonly stale: readonly StaleCell[];
  readonly headings: boolean;
}

/** Paint a laid-out window into the stage: the canvas, its accessible rows, and the overlays. */
export function paintWindow(els: SurfaceElements, layout: SheetLayout, p: WindowPaint): void {
  const { box } = p;
  els.stage.style.width = `${box.width}px`;
  els.stage.style.height = `${box.height}px`;
  const doc = els.grid.ownerDocument;
  let canvas = els.grid.querySelector('canvas');
  if (!canvas) {
    canvas = doc.createElement('canvas');
    canvas.setAttribute('aria-hidden', 'true');
  }
  paintSheet(canvas, layout, {
    scale: box.scale,
    width: p.map.width,
    height: p.map.height,
    gridlines: layout.showGridLines,
    frozenLines: true,
    pictures: p.pictures,
    devicePixelRatio: hostWindowOf(els.grid).devicePixelRatio || 1,
  });
  els.grid.style.left = `${box.headWidth}px`;
  els.grid.style.top = `${box.headHeight}px`;
  // The first press selects the active cell (`x:selection/@activeCell`, `CT_Selection`,
  // ECMA-376 Part 1, 18.3.1.78). Keep the canvas in the document during this repaint.
  // Removing it can cancel the double-click. See `double-click-canvas.test.ts`.
  const rows = accessibleGrid(doc, layout, p.labels);
  const before = canvas.nextElementSibling;
  if (before) before.replaceWith(rows);
  else els.grid.replaceChildren(canvas, rows);
  drawHeadings(els, layout, box, p.selection, p.headings);
  drawSelection(els, box, p.map, p.selection, p.active, p.pending, p.stale);
}

/** What the input events of the surface call (`bindSurface`). */
export interface SurfaceInput {
  /** The editor, as the key table and the clipboard events read it. */
  readonly editor: GridKeyHost &
    ClipboardEventHost &
    Pick<XlsxEditorInstance, 'subscribe' | 'snapshot'>;
  readonly pointer: GridPointer;
  /** The cell editor's input, when one is open. */
  input(): HTMLTextAreaElement | null;
  /** The stage of the surface that the editor shows now, or null while none is attached. */
  stage(): HTMLElement | null;
  beginEdit(text: string | undefined, mode: CellEditMode): void;
  onScroll(): void;
  /** Mod+wheel and a trackpad pinch zoom (`WheelZoom`); a plain wheel scrolls. */
  onWheel(e: WheelEvent): void;
  /** The words that say how to leave the grid, when Escape arms its exit (`grid-exit.ts`). */
  exitHint(): string;
  /** The live region of the grid. */
  readonly live: Pick<LiveAnnouncer, 'say' | 'entered'>;
  /** The handlers of the grid context menu (`grid-context-menu.ts`). */
  readonly menus: GridContextMenuInput['menus'];
}

/**
 * Listen to the input events of a mounted surface: scroll, keys, the wheel, the clipboard
 * events, the exit from the grid, the focus that enters the grid, the pointer, a double-click
 * that edits a cell in place or fits a heading edge, and an input method that starts on the
 * grid. Each listener adds its cleanup to `cleanups`.
 */
export function bindSurface(cleanups: (() => void)[], els: SurfaceElements, s: SurfaceInput): void {
  // First, so a press that writes a formula reference never reaches the listeners below. Its
  // listeners are not commands (`formula-draft.ts`).
  const formula = formulaDraftOf(s.editor);
  if (formula) cleanups.push(formula.attach(els, s.pointer, s.editor));
  // Each event is one command of the editor: its listeners hear after the handler returns.
  const on = listener(cleanups, (run) => editorCommand(s.editor, run));
  on(els.scroller, 'scroll', () => s.onScroll());
  // Escape, then Tab or Shift+Tab, leaves the grid from any cell (`grid-exit.ts`).
  const exit = new GridExit((armed) => {
    const hint = armed ? s.exitHint() : null;
    showExitCue(els, hint);
    if (hint !== null) s.live.say(hint);
  });
  on(els.scroller, 'keydown', (e) => {
    if (exit.beforeKeyTable(e, els.scroller)) return;
    handleGridKey(s.editor, e, els.scroller);
    exit.afterKeyTable(e, els.scroller);
  });
  on(els.scroller, 'focusout', () => exit.reset());
  // A press anywhere disarms the exit, also on the chrome, which keeps the focus on the grid.
  on(els.scroller.ownerDocument.documentElement, 'pointerdown', () => exit.reset(), {
    capture: true,
  });
  on(els.scroller, 'wheel', (e) => s.onWheel(e), { passive: false });
  const clip = clipboardHandlers(s.editor, els.scroller);
  on(els.scroller, 'copy', clip.onCopy);
  on(els.scroller, 'cut', clip.onCut);
  on(els.scroller, 'paste', clip.onPaste);
  on(els.scroller, 'focus', clip.onFocus);
  bindEntry(on, els, s);
  // The grid or its cell editor has the keyboard now, not the formula bar (`edit-field.ts`).
  on(els.scroller, 'focusin', () => releaseEditField(s.editor));
  on(els.scroller, 'pointerdown', clip.onPress);
  on(els.stage, 'pointermove', (e) => s.pointer.move(e));
  on(els.stage, 'pointercancel', (e) => s.pointer.cancel(e));
  on(els.stage, 'lostpointercapture', (e) => s.pointer.lost(e));
  // A double-click on a heading edge fits its columns or rows to their content, and a
  // double-click on a cell edits it in place, as F2 does, unless one of its presses extended the
  // selection or pressed another cell (`double-press.ts`). The cell comes first: when the grid
  // moved between the presses, a heading edge can be under the pointer now.
  on(els.stage, 'dblclick', (e) => {
    if (e.target === s.input()) return;
    if (s.pointer.takeDouble()) {
      e.preventDefault();
      s.beginEdit(undefined, 'edit');
    } else if (s.pointer.fit(e)) e.preventDefault();
  });
  // A third click selects the whole text of the cell editor. The browser does it when the editor is
  // under the pointer. After the grid moved the editor away, this does (`double-press.ts`).
  on(els.stage, 'click', (e) => {
    if (!s.pointer.takeRepeat(e.detail) || e.target === s.input()) return;
    s.beginEdit(undefined, 'edit');
    s.input()?.select();
  });
  // A message can cover the cell of the first press (`strip-press.ts`).
  bindStripPress(on, els.scroller, s);
  // A message that does not fit in the strip has a button for its full text (`strip-details.ts`).
  bindStripDetails(on, cleanups, els.scroller, s.input, () => formula?.dismissHelp());
  // A secondary press, Shift+F10, or the Menu key asks for the grid context menu.
  bindGridContextMenu(on, els, {
    pointer: s.pointer,
    input: s.input,
    stage: s.stage,
    selection: () => s.editor.selection,
    menus: s.menus,
  });
  // An input method that starts on the grid composes in the cell editor (`grid-keys.ts`).
  on(els.scroller, 'compositionstart', (e) => {
    if (e.target === els.scroller) s.beginEdit('', 'enter');
  });
}

/**
 * The focus that enters the grid from outside it says the selection (`LiveAnnouncer.entered`),
 * unless the step that moved the focus said its own words. A focus from inside the grid, such
 * as from the cell editor, is no entry. A browser that blurs the hidden cell editor before the
 * grid takes the focus gives no `relatedTarget`, so a blur in the grid to no element marks the
 * task as one that left from inside (`TaskMark`). A press on the stage, or the release of a
 * tap, focuses the grid before it selects (`GridPointer`): the entry waits for the end of the
 * press, and is said only when the press said nothing, such as a press on the active cell.
 */
function bindEntry(on: ReturnType<typeof listener>, els: SurfaceElements, s: SurfaceInput): void {
  const leftInside = new TaskMark(hostTimers(() => els.scroller));
  let pressing = false;
  let entry = false;
  const press = (run: () => void) => {
    pressing = true;
    let entered = false;
    try {
      run();
    } finally {
      [pressing, entered, entry] = [false, entry, false];
    }
    if (entered) s.live.entered();
  };
  on(els.stage, 'pointerdown', (e) => press(() => s.pointer.down(e)));
  on(els.stage, 'pointerup', (e) => press(() => s.pointer.up(e)));
  on(els.scroller, 'focusout', (e) => {
    if (!e.relatedTarget) leftInside.note();
  });
  on(els.scroller, 'focus', (e) => {
    const from = e.relatedTarget as Node | null;
    if (from ? els.scroller.contains(from) : leftInside.held) return;
    if (pressing) entry = true;
    else s.live.entered();
  });
}
