// Where an open menu panel of the menu bar stands, so that it stays inside the viewport. After
// `toolbarPanelPlacement` of docx-editor/packages/core/src/editor/toolbar-fit.ts and its hook
// docx-editor/packages/react/src/editor/menu/menu-panel-placement.ts at ad686574 (EigenPal).
// Differences from DOCX Editor:
// - It places every panel of the bar, not only the "More" panel: a bar menu's panel lines up with
//   its trigger's start edge first (the "More" panel with its end edge), and a submenu opens at
//   the end of its row first, and toward the start of the bar when the end has no room.
// - It reads the direction: in a right-to-left bar, start and end swap sides.
// - A submenu also moves up when its bottom would pass the bottom of the viewport. When neither
//   side of its row has room, it opens above or below the row and never over it: a second press
//   at the same point must reach the row, and not a command of the submenu. A bar menu's
//   panel keeps its top under the trigger, and its height is limited to the viewport space
//   below the trigger: a tall menu on a short viewport scrolls (`data-scrolls`). A submenu of a
//   panel that scrolls is placed against the viewport (`position: fixed`), so the scroll box of
//   its panel does not clip it, and it follows its row when that panel scrolls.
// - The DOM step (`placeMenuPanel`) is core's, so the React and Vue panels place the same way.

import { hostWindowOf } from './host-realm.ts';

/** The margin that a panel keeps from each viewport edge, in px. @internal */
export const MENU_PANEL_MARGIN = 8;

/** The gap between a submenu panel and its row, in px (the stylesheet's `100% + 4px`). */
const SUBMENU_GAP = 4;
/** How far a submenu panel stands above its row, in px (the stylesheet's `top: -5px`). */
const SUBMENU_RAISE = 5;
/** The gap between a bar menu's panel and its trigger, in px (the stylesheet's `100% + 2px`). */
const PANEL_GAP = 2;

/** A box in viewport px. @internal */
export interface MenuBox {
  readonly left: number;
  readonly right: number;
  readonly top: number;
  readonly bottom: number;
}

/** Where a panel opens, in viewport px. @internal */
export interface MenuPanelPlacement {
  readonly left: number;
  readonly top: number;
  /** The side of the anchor where the panel opens, or `clamped` when no side has room. */
  readonly side: 'start' | 'end' | 'clamped';
  /**
   * The tallest the panel may be: the viewport space below the trigger for a bar menu's panel,
   * the viewport less both margins for a submenu beside its row, and the space on its side of the
   * row for a submenu above or below it.
   */
  readonly maxHeight: number;
}

/**
 * Keep a panel inside the viewport. `anchor` is the trigger of a bar menu's panel, or the row of
 * a submenu panel. A bar menu's panel lines up with the trigger's start edge first, or its end
 * edge with `prefer: 'end'` (the "More" menu at the end of the bar); a submenu opens at the end
 * of its row first. When the preferred side has no room the panel takes the other side, and when
 * neither has room it is clamped to the margins. A submenu also moves up as far as it must to
 * keep its bottom inside the viewport. A clamped submenu would cover its row, so it opens above
 * the row, or below it when only that side has room for its height, and with room on neither, on
 * the taller side. Above comes first because a pointer goes down a menu: the rows after the open
 * one stay free. `maxHeight` limits the panel to the viewport. @internal
 */
export function menuPanelPlacement(input: {
  readonly submenu: boolean;
  readonly rtl: boolean;
  readonly prefer?: 'start' | 'end';
  readonly anchor: MenuBox;
  readonly width: number;
  readonly height: number;
  readonly viewportWidth: number;
  readonly viewportHeight: number;
  readonly margin?: number;
}): MenuPanelPlacement {
  const margin = input.margin ?? MENU_PANEL_MARGIN;
  const { anchor, rtl } = input;
  const width = Math.min(input.width, Math.max(0, input.viewportWidth - margin * 2));
  const min = margin;
  const max = input.viewportWidth - margin - width;
  // The left edge of the panel on each side of the anchor.
  const starts = input.submenu
    ? rtl
      ? anchor.right + SUBMENU_GAP
      : anchor.left - SUBMENU_GAP - width
    : rtl
      ? anchor.right - width
      : anchor.left;
  const ends = input.submenu
    ? rtl
      ? anchor.left - SUBMENU_GAP - width
      : anchor.right + SUBMENU_GAP
    : rtl
      ? anchor.left
      : anchor.right - width;
  const order: ['start' | 'end', number][] =
    input.submenu || input.prefer === 'end'
      ? [
          ['end', ends],
          ['start', starts],
        ]
      : [
          ['start', starts],
          ['end', ends],
        ];
  const fits = order.find(([, left]) => left >= min && left <= max);
  const [side, left] = fits ?? ['clamped' as const, Math.max(min, Math.min(order[0]![1], max))];
  const bottom = Math.max(margin, input.viewportHeight - margin);
  if (input.submenu && !fits) {
    // The edges of the row, inside the margins: a row can be scrolled out of the viewport.
    const rowTop = Math.max(margin, Math.min(anchor.top, bottom));
    const rowBottom = Math.max(margin, Math.min(anchor.bottom, bottom));
    const above = rowTop - margin;
    const below = bottom - rowBottom;
    const up = above >= input.height || (below < input.height && above >= below);
    return up
      ? { left, top: rowTop - Math.min(input.height, above), side, maxHeight: above }
      : { left, top: rowBottom, side, maxHeight: below };
  }
  const top = input.submenu
    ? Math.max(
        margin,
        Math.min(anchor.top - SUBMENU_RAISE, input.viewportHeight - margin - input.height)
      )
    : anchor.bottom + PANEL_GAP;
  const maxHeight = Math.max(0, input.submenu ? bottom - margin : bottom - top);
  return { left, top, side, maxHeight };
}

/** How to close the open submenu of each menu panel: a panel shows one submenu at a time. */
const openSubmenus = new WeakMap<HTMLElement, () => void>();

/**
 * Place an open panel of the menu bar inside the viewport of its own window: it measures the
 * panel and its anchor (the parent element: the bar menu or the submenu row), and sets its
 * `left`, `top`, and `max-height` against that parent. A panel taller than its limit gets
 * `data-scrolls`, which the stylesheet scrolls. A submenu with `close` closes the other
 * open submenu of its panel, and closes with that panel: a touch and a key send no hover that
 * leaves it. Returns a function that stops the placement on a resize of the window. @internal
 */
export function placeMenuPanel(
  panel: HTMLElement,
  options: {
    readonly submenu: boolean;
    readonly prefer?: 'start' | 'end';
    readonly close?: () => void;
  }
): () => void {
  const view = hostWindowOf(panel);
  const place = (): void => {
    const parent = panel.parentElement;
    if (!parent || panel.hidden) return;
    const box = parent.getBoundingClientRect();
    const anchor = options.submenu
      ? (parent.querySelector<HTMLElement>(':scope > [aria-haspopup="menu"]') ?? parent)
      : parent;
    // Measure the height that the panel needs, not its last limit.
    const { scrollTop } = panel;
    panel.style.maxHeight = '';
    const at = menuPanelPlacement({
      submenu: options.submenu,
      rtl: view.getComputedStyle(panel).direction === 'rtl',
      ...(options.prefer ? { prefer: options.prefer } : {}),
      anchor: anchor.getBoundingClientRect(),
      width: panel.offsetWidth,
      height: panel.offsetHeight,
      viewportWidth: view.innerWidth,
      viewportHeight: view.innerHeight,
    });
    panel.style.maxHeight = `${at.maxHeight}px`;
    panel.style.right = 'auto';
    // In a panel that scrolls, a submenu stands against the viewport, out of the scroll box.
    const fixed = options.submenu && !!parent.closest('.xlsx-menu-panel[data-scrolls]');
    panel.style.position = fixed ? 'fixed' : '';
    const origin = fixed ? { left: 0, top: 0 } : box;
    panel.style.left = `${at.left - origin.left}px`;
    panel.style.top = `${at.top - origin.top}px`;
    if (fixed) {
      // A transformed host moves the box of `fixed`: the difference corrects a translation.
      const moved = panel.getBoundingClientRect();
      panel.style.left = `${2 * at.left - moved.left}px`;
      panel.style.top = `${2 * at.top - moved.top}px`;
    }
    panel.toggleAttribute('data-scrolls', panel.scrollHeight > panel.clientHeight + 1);
    if (scrollTop) panel.scrollTop = scrollTop;
  };
  place();
  view.addEventListener('resize', place);
  // A submenu follows its row when a panel that holds the row scrolls: its own, or an outer one.
  const holders: HTMLElement[] = [];
  const holderOf = (node: HTMLElement) =>
    node.parentElement?.closest<HTMLElement>('.xlsx-menu-panel');
  if (options.submenu) for (let at = holderOf(panel); at; at = holderOf(at)) holders.push(at);
  const [outer] = holders;
  for (const holder of holders) holder.addEventListener('scroll', place, { passive: true });
  const { close } = options;
  if (outer && close) {
    const other = openSubmenus.get(outer);
    openSubmenus.set(outer, close);
    other?.();
  }
  return () => {
    view.removeEventListener('resize', place);
    for (const holder of holders) holder.removeEventListener('scroll', place);
    if (outer && openSubmenus.get(outer) === close) openSubmenus.delete(outer);
    if (panel.hidden) openSubmenus.get(panel)?.();
    for (const name of ['left', 'right', 'top', 'max-height', 'position'])
      panel.style.removeProperty(name);
    panel.removeAttribute('data-scrolls');
  };
}

// After `placeInViewport` of pptx-editor/packages/react/src/ContextMenu.tsx at 9d7d60b7.
/**
 * Where the grid context menu opens around the point (`x`, `y`), in viewport px: below and toward
 * the end of the point first, above it when the bottom has no room, and toward the start when the
 * end has no room; clamped to the margins when neither side has room. @internal
 */
export function contextMenuPlacement(input: {
  readonly x: number;
  readonly y: number;
  readonly rtl: boolean;
  readonly width: number;
  readonly height: number;
  readonly viewportWidth: number;
  readonly viewportHeight: number;
  readonly margin?: number;
}): { readonly left: number; readonly top: number; readonly maxHeight: number } {
  const margin = input.margin ?? MENU_PANEL_MARGIN;
  const maxHeight = Math.max(0, input.viewportHeight - margin * 2);
  const width = Math.min(input.width, Math.max(0, input.viewportWidth - margin * 2));
  const height = Math.min(input.height, maxHeight);
  const clamp = (v: number, size: number, room: number) =>
    Math.max(margin, Math.min(v, room - margin - size));
  const toEnd = input.rtl ? input.x - width : input.x;
  const toStart = input.rtl ? input.x : input.x - width;
  const endFits = toEnd >= margin && toEnd + width <= input.viewportWidth - margin;
  const left = clamp(endFits ? toEnd : toStart, width, input.viewportWidth);
  // Below the point when it fits, else above it when that fits, else as near the point as the
  // viewport allows.
  const below = input.y + height <= input.viewportHeight - margin;
  const above = input.y - height >= margin;
  const top = clamp(below || !above ? input.y : input.y - height, height, input.viewportHeight);
  return { left, top, maxHeight };
}

/**
 * Place the grid context menu `panel` at the point (`x`, `y`) in window px. `anchor` is the
 * panel's parent: it stands at the point with `position: fixed`, also inside a host that
 * translates the editor, and the panel stands against it inside the viewport
 * (`contextMenuPlacement`). Where the browser has the top layer (`popover="manual"`), the anchor
 * goes there, so no host element with a higher stacking order covers the menu; elsewhere the
 * stylesheet's `--doc-z-context` orders it. A panel taller than the viewport scrolls
 * (`data-scrolls`). Returns a function that stops the placement and leaves the top layer.
 * @internal
 */
export function placeContextMenu(
  anchor: HTMLElement,
  panel: HTMLElement,
  x: number,
  y: number
): () => void {
  const view = hostWindowOf(panel);
  const layer = anchor as HTMLElement & { showPopover?: () => void; hidePopover?: () => void };
  let raised = false;
  if (typeof layer.showPopover === 'function') {
    try {
      anchor.setAttribute('popover', 'manual');
      layer.showPopover();
      raised = true;
    } catch {
      // A browser that refuses the top layer keeps the stacking order of the stylesheet.
    }
  }
  anchor.style.position = 'fixed';
  anchor.style.left = `${x}px`;
  anchor.style.top = `${y}px`;
  // A transformed host moves the box of `fixed`: the difference corrects a translation.
  const moved = anchor.getBoundingClientRect();
  anchor.style.left = `${2 * x - moved.left}px`;
  anchor.style.top = `${2 * y - moved.top}px`;
  const place = (): void => {
    const at = contextMenuPlacement({
      x,
      y,
      rtl: view.getComputedStyle(panel).direction === 'rtl',
      width: panel.offsetWidth,
      height: panel.offsetHeight,
      viewportWidth: view.innerWidth,
      viewportHeight: view.innerHeight,
    });
    panel.style.maxHeight = `${at.maxHeight}px`;
    panel.style.right = 'auto';
    panel.style.left = `${at.left - x}px`;
    panel.style.top = `${at.top - y}px`;
    panel.toggleAttribute('data-scrolls', panel.scrollHeight > panel.clientHeight + 1);
  };
  place();
  view.addEventListener('resize', place);
  return () => {
    view.removeEventListener('resize', place);
    if (!raised) return;
    try {
      layer.hidePopover?.();
    } catch {
      // The anchor already left the top layer.
    }
  };
}
