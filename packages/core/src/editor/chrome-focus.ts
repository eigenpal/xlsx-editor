// A press on a toolbar returns focus from a button to the grid. It also commits an open
// sheet rename first (`rename-commit.ts`). F6 and Shift+F6 move the keyboard
// among the editor's regions. The adapters give the keyboard to the grid with `focusOpenEdit`
// (`edit-field.ts`), so the field of an open cell edit keeps it at its caret. Moved from
// the original adapter (`chrome.tsx`, `toolbar/parts.tsx`, and `landmarks.ts`). Each function reads a
// structural event, which native and synthetic events both satisfy. Adapter
// support, not a stable API.
//
// F6 and Shift+F6 visit, in this order: the menu bar (its tab stop), the toolbar, the formula
// bar (its name box first), the grid, the button of a message that is cut (`strip-details.ts`), and
// the footer (the sheet tabs and the zoom control). A region that the host's layout does not
// render, and a strip with no shown button, is skipped. The grid takes the focus through the editor,
// so its own focus rules apply. F6 in the formula bar with an open cell edit commits the edit first,
// as F6 in the cell editor does. A refused commit keeps the keyboard in the bar, except that F6
// goes to the button when the reason is cut, and the edit stays open.

import { editorInstanceScope } from './popup-escape.ts';
import { blockNextClick, commitFocusedRename, renameFocused } from './rename-commit.ts';
import type { XlsxEditorInstance } from './xlsx-editor.ts';

/** The part of a mouse event that the press guards read. @internal */
export interface ChromePress {
  readonly target: EventTarget | null;
  readonly currentTarget: EventTarget | null;
  preventDefault(): void;
}

/** Whether `target` is a form field, which keeps its own press. */
function isField(target: EventTarget | null): boolean {
  const tag = (target as { tagName?: string } | null)?.tagName;
  return tag === 'INPUT' || tag === 'SELECT' || tag === 'TEXTAREA';
}

/** Keep the grid's focus when chrome is pressed, except in a form field. @internal */
export function keepGridFocus(e: Pick<ChromePress, 'target' | 'preventDefault'>): void {
  if (isField(e.target)) return;
  e.preventDefault();
}

/** A control that is disabled: native, `aria-disabled`, or `data-disabled`. */
const DISABLED = '[disabled], [aria-disabled="true"], [data-disabled]';

/**
 * Keep the grid's focus when the toolbar is pressed, except in a form field. An open sheet
 * rename commits first, as a blur does (`rename-commit.ts`). The click of the press runs no
 * command when the store refuses the name, so the reason stays in view, and when the pressed
 * control was disabled at the press: the commit can enable it (Undo), and its click must not
 * act. @internal
 */
export function guardToolbarMousedown(e: ChromePress): void {
  if (isField(e.target)) return;
  e.preventDefault();
  const target = e.target as Element;
  const from = e.currentTarget as Node;
  // Read the disabled state before the commit changes it.
  const pressed = target.closest?.(DISABLED);
  const disabled = !!pressed && from.contains(pressed);
  const renaming = renameFocused(from);
  if (!commitFocusedRename(from) || (renaming && disabled)) blockNextClick(from);
}

/**
 * The packaged buttons that hold the keyboard in a bar: a slot, a list, a color caret, a group
 * menu, "More", and a menu of the menu bar. A control of the host is none of them.
 */
const BAR_BUTTONS =
  '.xlsx-toolbar-button[data-slot], .xlsx-toolbar-select, .xlsx-toolbar-colorsplit-caret, ' +
  '.xlsx-toolbar-button[data-group-menu], .xlsx-toolbar-more > .xlsx-toolbar-button, ' +
  '.xlsx-menu-trigger';

/**
 * Give the keyboard to the grid when a press on a bar finds it on a packaged button of the bars
 * of the same editor. A keyboard close of a list, a menu, or a dialog leaves it there, and the
 * press moves no focus, so the next typed key would be lost. The focus stays in an open popup,
 * which has its own rules (`popup-escape.ts`), and between two menus of the menu bar
 * (`followPressedTrigger`). It also stays in a field, a control of the host, or another editor.
 */
function releaseBarButton(from: HTMLElement, target: Element, focusGrid: () => void): void {
  const active = (from.getRootNode() as Document | ShadowRoot).activeElement;
  // A press in a host popup outside the bar can still reach the handler of its component tree.
  if (!active?.matches(BAR_BUTTONS) || !from.contains(target)) return;
  if (active.closest('[data-popup]') || target.closest('[data-popup]')) return;
  if (active.closest('[role="menubar"]')?.contains(target)) return;
  if (!from.contains(active)) {
    const instance = editorInstanceScope(from);
    if (!instance || editorInstanceScope(active) !== instance) return;
  }
  focusGrid();
}

/**
 * The press guard of the root of a bar: `guardToolbarMousedown`, and then a packaged button of the
 * bars gives the keyboard to the grid (`releaseBarButton`). @internal
 */
export function guardBarMousedown(e: ChromePress, focusGrid: () => void): void {
  guardToolbarMousedown(e);
  if (!isField(e.target))
    releaseBarButton(e.currentTarget as HTMLElement, e.target as Element, focusGrid);
}

/** The part of a key event that the region keys read. @internal */
export interface RegionKey {
  readonly key: string;
  readonly altKey: boolean;
  readonly ctrlKey: boolean;
  readonly metaKey: boolean;
  readonly shiftKey: boolean;
  preventDefault(): void;
}

/** The regions that F6 visits, in order. */
const REGIONS = [
  '[role="menubar"]',
  '[role="toolbar"]',
  '.xlsx-formula-bar',
  '.xlsx-scroller',
  '.xlsx-status-strip',
  '.xlsx-footer',
] as const;

/** The button of a cut message in `root`, when it shows. */
const moreButton = (root: Element | null): HTMLElement | null =>
  root?.querySelector<HTMLElement>('.xlsx-status-strip > .xlsx-status-more:not([hidden])') ?? null;

/**
 * Move the keyboard from a refused cell edit in `from` to the button that shows the whole reason,
 * when the reason is cut. The edit stays open. Returns whether the button took the keyboard.
 */
export function focusCutMessage(from: Element): boolean {
  const button = moreButton(from.closest('.xlsx-editor'));
  button?.focus();
  return button !== null;
}

/** The control that takes the keyboard in a region: the selected tab, else the first control. */
function entryOf(region: Element): HTMLElement | null {
  if (region.matches('.xlsx-status-strip')) return moreButton(region.parentElement);
  return (
    region.querySelector<HTMLElement>('[role="tab"][aria-selected="true"]') ??
    // The menu bar's one tab stop.
    region.querySelector<HTMLElement>('[role="menuitem"][tabindex="0"]') ??
    region.querySelector<HTMLElement>('button, select, input, textarea, [tabindex="0"]')
  );
}

/** Handle F6 and Shift+F6 inside `root`. Returns whether the key moved the focus. @internal */
export function cycleRegion(
  e: RegionKey,
  root: HTMLElement,
  editor: XlsxEditorInstance | null
): boolean {
  if (e.key !== 'F6' || e.altKey || e.ctrlKey || e.metaKey) return false;
  const regions = REGIONS.map((s) => root.querySelector(s)).filter((r): r is Element => r !== null);
  if (regions.length === 0) return false;
  const active = root.ownerDocument.activeElement;
  const at = regions.findIndex((r) => active !== null && r.contains(active));
  const bar = regions[at]?.matches('.xlsx-formula-bar') === true;
  if (bar && editor?.snapshot().editing && !editor.commitEdit().ok) {
    e.preventDefault();
    if (!e.shiftKey) focusCutMessage(root);
    return true;
  }
  const step = e.shiftKey ? -1 : 1;
  const from = at < 0 ? (e.shiftKey ? 0 : -1) : at;
  for (let i = 1; i <= regions.length; i += 1) {
    const region = regions[(from + step * i + regions.length * 2) % regions.length]!;
    if (region.matches('.xlsx-scroller')) {
      if (!editor) continue;
      editor.focus();
      e.preventDefault();
      return true;
    }
    const entry = entryOf(region);
    if (!entry) continue;
    entry.focus();
    e.preventDefault();
    return true;
  }
  return false;
}
