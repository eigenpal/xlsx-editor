// Copied from docx-editor/packages/core/src/editor/popup-escape.ts at a0825f1f (EigenPal),
// which equals the file as b0c962c1 last changed it. Differences: the instance container is
// the `.xlsx-editor` that holds the grid surface (`.xlsx-surface`) instead of the
// `.docx-editor` that holds the pages (`.docx-pages`), so focus in the grid keeps a popup open
// where focus in the pages does; the editor's own modals carry `data-xlsx-dialog` or
// `data-xlsx-modal` instead of `data-docx-dialog` or `data-docx-modal`; and the comments say
// "grid" for "pages", "keyboard" for "caret" in the focus rule, and the one line of the
// instance-container comment is rewrapped. Five intended differences in the logic. A press in a
// modal dialog of this editor does not close the popup under it, because the dialog gives the
// keyboard back to the popup when it closes. A dialog that holds the popup itself is not above
// it, so a press, a focus move, or an Escape beside the popup closes it. A press that closes a
// popup with the focus in it moves the focus first (`releaseKeyboard`, and `releasePopupFocus`
// for a press on the popup's own trigger). The return of the keyboard to the field of an open
// cell edit (`edit-field.ts`) closes no popup, as focus in the grid does not. And an Escape from
// outside the editor that closes the popup also calls `preventDefault` (not `stopPropagation`).
// One Escape closes one layer, and the open popup is the top layer. A host that closes its own
// layer on Escape, such as a side panel that holds the editor, checks `defaultPrevented` and
// keeps its layer open; in DOCX Editor, the same Escape closed the popup and the panel.
//
// Escape for toolbar popups (pickers, the overflow panel) that open with focus left in
// the grid.
//
// Toolbar mousedown keeps the caret in the grid, so a popup opened by a click never has
// focus and its own keydown handler never hears the key. The surface, meanwhile, spends
// Escape on its transient modes (format painter, header/footer, note scope). A bubbling
// listener therefore loses the race: the first Escape leaves the mode and the popup stays.
//
// THE RULE, shared by both adapters: while the popup is open, listen on its ownerDocument
// in the CAPTURE phase. On Escape (never mid-composition), close the popup. When the key
// comes from inside this editor (the popup, the chrome root that holds it, the instance's
// `.xlsx-editor` container, or its viewport), also prevent the default and stop
// propagation, so the surface does not spend the same key on its mode. When the key comes
// from elsewhere (a host input, a host dialog, another editor), close the popup, prevent the
// default so the host knows that the key closed a layer, and let the key go on. Ownership reads the event's composed path, so a popup inside a
// shadow root still recognises its own keys.
//
// NESTED POPUPS: listeners on one node run in the order they were added, so an outer panel
// hears Escape before a dropdown opened inside it. The panel passes `skip` with
// `hasOpenNestedPopup`, the dropdown closes, and the next Escape closes the panel.
//
// FOCUS: a popup also closes when focus moves somewhere outside it and outside the grid,
// such as the find field or a host input. See `listenForPopupFocusLeave`.
//
// OUTSIDE PRESS: the painted grid cancel `pointerdown`, and a cancelled `pointerdown`
// suppresses the compatibility `mousedown`. A `mousedown` listener therefore never hears a
// press on the grid. A press in a dialog above the popup is not outside. See
// `listenForOutsidePress`. Nor is a press on the popup's own trigger: its click closes the popup,
// and the adapter calls `releasePopupFocus` first.

import { editTakesFocus } from './edit-field.ts';
import { hostDocumentOf, isDomNode, isElementNode } from './host-realm.ts';

/** How {@link listenForPopupEscape} decides and acts. @internal */
export interface PopupEscapeOptions {
  /** The popup's root. Its `ownerDocument` receives the listener. */
  readonly popup: HTMLElement;
  /** Whether a node belongs to the popup (its trigger, list, or a separate panel). */
  readonly contains: (node: Node) => boolean;
  /** Elements of this editor beyond its `.xlsx-editor` container, such as the viewport. */
  readonly editorElements?: () => readonly (Element | null | undefined)[];
  /**
   * The chrome root that holds the popup, such as the toolbar or the menu bar. It scopes
   * itself with its own `.xlsx-editor` class, and a key from it counts as this editor's.
   */
  readonly chromeRoot?: () => Element | null | undefined;
  /** Return true to leave this Escape to someone else (an input that owns the key). */
  readonly skip?: (event: KeyboardEvent) => boolean;
  /** Close the popup. `fromInside` is true when the key came from inside the popup. */
  readonly close: (fromInside: boolean) => void;
}

/**
 * The nearest `.xlsx-editor` around `from` that holds the painted grid, or null.
 *
 * Chrome parts carry their own styling-only `xlsx-editor` class, so the first match from
 * a toolbar is the toolbar. The instance container is the first one with the grid surface inside.
 *
 * @internal
 */
export function editorInstanceScope(from: Element | null): Element | null {
  let root = from?.closest('.xlsx-editor') ?? null;
  while (root && !root.querySelector('.xlsx-surface')) {
    root = root.parentElement?.closest('.xlsx-editor') ?? null;
  }
  return root;
}

/**
 * Close an open toolbar popup on Escape, ahead of the surface. Returns the disposer.
 *
 * Shared adapter glue, not for hosts.
 *
 * @internal
 */
export function listenForPopupEscape(options: PopupEscapeOptions): () => void {
  const owner = options.popup.ownerDocument;
  const onKeyDown = (event: KeyboardEvent): void => {
    if (event.key !== 'Escape' || event.isComposing || event.keyCode === 229) return;
    if (options.skip?.(event)) return;
    const path = event.composedPath();
    const origin = path[0] ?? event.target;
    const target = isDomNode(origin) ? origin : null;
    const fromInside = target !== null && options.contains(target);
    // A modal dialog above the popup, which the popup may have opened, owns its own Escape.
    if (!fromInside && inEditorModalDialog(target, options.popup)) return;
    const owners = [
      editorInstanceScope(options.popup),
      options.chromeRoot?.(),
      ...(options.editorElements?.() ?? []),
    ];
    const own = fromInside || owners.some((element) => element != null && path.includes(element));
    options.close(fromInside);
    event.preventDefault();
    if (own) event.stopPropagation();
  };
  owner.addEventListener('keydown', onKeyDown, true);
  return () => owner.removeEventListener('keydown', onKeyDown, true);
}

/**
 * Whether `node` is inside a modal dialog of the editor that owns `popup`: one the editor
 * marks as its own (`data-xlsx-dialog` on its dialog parts, `data-xlsx-modal` on its other
 * modals, including native `showModal()` dialogs), or a modal inside the editor's instance
 * container. Editor dialogs may render outside the editor. A host's own modal (a component
 * library dialog elsewhere on the page) is not the editor's, so focus, Escape, or a press there
 * still closes the popup. Nor is a dialog that holds the popup above it.
 */
function inEditorModalDialog(node: Node | null, popup: Node): boolean {
  const element = isElementNode(node) ? node : (node?.parentElement ?? null);
  const dialog = element?.closest('[aria-modal="true"], [data-xlsx-modal]');
  if (!dialog || dialog.contains(popup)) return false;
  if (dialog.hasAttribute('data-xlsx-dialog') || dialog.hasAttribute('data-xlsx-modal'))
    return true;
  const from = isElementNode(popup) ? popup : popup.parentElement;
  return editorInstanceScope(from)?.contains(dialog) === true;
}

/** What an open nested popup leaves in the panel: an expanded trigger or the popup itself. */
const NESTED_POPUP = '[aria-expanded="true"], [role="menu"], [role="listbox"], [role="dialog"]';

/**
 * Whether a nested popup inside `panel` is open. Its own Escape listener closes it, and
 * the panel stays open for the next Escape.
 *
 * @internal
 */
export function hasOpenNestedPopup(panel: Element | null): boolean {
  return panel?.querySelector(NESTED_POPUP) != null;
}

/** How {@link listenForPopupFocusLeave} decides. @internal */
export interface PopupFocusLeaveOptions {
  /** The popup's root. Its `ownerDocument` receives the listener. */
  readonly popup: HTMLElement;
  /** Whether a node belongs to the popup (its trigger, list, or a separate panel). */
  readonly contains: (node: Node) => boolean;
  /** Close the popup. */
  readonly close: () => void;
}

/**
 * Close an open popup when focus moves outside it, for example to the find field after
 * Ctrl+F or to a host input. Two moves keep the popup open: focus that lands in the painted
 * grid, or that the chrome gives back to an open cell edit (`edit-field.ts`), because a toolbar
 * click leaves the keyboard there while the popup is open, and focus that enters one of this
 * editor's modal dialogs, because the popup may have opened it and the dialog returns focus to
 * its opener when it closes. A host's own modal dialog closes the popup like any other control.
 * Returns the disposer.
 *
 * @internal
 */
export function listenForPopupFocusLeave(options: PopupFocusLeaveOptions): () => void {
  const owner = options.popup.ownerDocument;
  const onFocusIn = (event: FocusEvent): void => {
    const origin = event.composedPath()[0] ?? event.target;
    if (editTakesFocus() || !isDomNode(origin) || options.contains(origin)) return;
    const element = isElementNode(origin) ? origin : origin.parentElement;
    // Focus that falls to <body> moves to no control, for example while a dialog unmounts.
    if (element === null || element === owner.body || element === owner.documentElement) return;
    if (element.closest('.xlsx-surface') || inEditorModalDialog(element, options.popup)) return;
    options.close();
  };
  owner.addEventListener('focusin', onFocusIn, true);
  return () => owner.removeEventListener('focusin', onFocusIn, true);
}

/** How {@link listenForOutsidePress} decides. @internal */
export interface OutsidePressOptions {
  /** A node of the popup. Its host document receives the listener. */
  readonly popup: Node | null | undefined;
  /** Whether a node belongs to the popup. Defaults to the popup's own `contains`. */
  readonly contains?: (node: Node) => boolean;
  /** Close the popup. */
  readonly close: (event: PointerEvent) => void;
  /**
   * Give the keyboard to the grid of the popup's editor. It runs before `close`, when the popup
   * holds the focus and the press is in the same editor. The adapters pass `focusOpenEdit`, so an
   * open cell edit takes the keyboard in the field that held it.
   */
  readonly focusGrid?: () => void;
}

/** The nearest editor instance on `path`, also from inside a shadow root of the host. */
function pressedInstance(path: readonly (EventTarget | null)[]): Element | null {
  for (const node of path)
    if (isElementNode(node) && node.matches('.xlsx-editor') && node.querySelector('.xlsx-surface'))
      return node;
  return null;
}

/**
 * Move the focus out of `popup`, which a press on `path` closes. A press on the chrome moves no
 * focus (`guardToolbarMousedown`), so the focus would fall to the page with the closed popup, and
 * the next key would be lost. The grid takes it. When the press stays in the panel that holds
 * the popup, the popup's trigger takes it, and the panel stays open. A pressed field or a
 * focusable control of the host still takes the focus after this, on its `mousedown`. A press on
 * the host page or in another editor moves nothing here.
 */
function releaseKeyboard(
  popup: Element,
  contains: (node: Node) => boolean,
  path: readonly (EventTarget | null)[],
  focusGrid: () => void
): void {
  const active = (popup.getRootNode() as Document | ShadowRoot).activeElement;
  if (!active || !contains(active)) return;
  const panel = popup.parentElement?.closest('[data-popup]');
  if (panel && path.includes(panel)) {
    popup.querySelector<HTMLElement>('[aria-haspopup]')?.focus({ preventScroll: true });
    return;
  }
  // A control outside the editor container still handles its own presses.
  const chrome = popup.closest('.xlsx-toolbar, .xlsx-menubar');
  const instance = pressedInstance(path);
  if ((chrome && path.includes(chrome)) || (instance && instance === editorInstanceScope(popup)))
    focusGrid();
}

/**
 * Move the focus out of the popup of `root`, before a click on its own trigger closes it. The
 * press on the trigger moves no focus, so the focus of an item would fall to the page with the
 * closed popup, and the next key would be lost. The grid takes it. In a panel that stays open, the
 * trigger takes it, as in `releaseKeyboard`. Focus outside the popup, such as in the grid or on
 * the trigger, stays where it is. `root` holds the trigger and the popup (`[data-popup]`).
 *
 * Shared adapter glue, not for hosts.
 *
 * @internal
 */
export function releasePopupFocus(root: HTMLElement | null, focusGrid: () => void): void {
  const active = (root?.getRootNode() as Document | ShadowRoot | undefined)?.activeElement;
  if (!root || !active || !root.querySelector('[data-popup]')?.contains(active)) return;
  if (!root.parentElement?.closest('[data-popup]')) focusGrid();
  else root.querySelector<HTMLElement>('[aria-haspopup]')?.focus({ preventScroll: true });
}

/**
 * Close an open popup when a press lands outside it. Returns the disposer.
 *
 * The listener is a capture-phase `pointerdown` on the popup's host document. Capture runs
 * before the surface cancels the press or stops its propagation, so a press on the painted
 * grid closes the popup too. A press counts as inside when any node on its composed path
 * belongs to the popup, so a popup in a shadow root, or one that holds a shadow root,
 * recognises its own presses. A press in one of this editor's modal dialogs, or on its backdrop,
 * keeps the popup open: the popup may have opened the dialog, and a cancel gives the keyboard
 * back to a control of the popup. With `focusGrid`, a press in the same editor that closes a
 * popup with the focus in it gives the keyboard to the grid (`releaseKeyboard`).
 *
 * Shared adapter glue, not for hosts.
 *
 * @internal
 */
export function listenForOutsidePress(options: OutsidePressOptions): () => void {
  const popup = options.popup;
  const doc = hostDocumentOf(popup);
  const contains = options.contains ?? ((node: Node) => popup?.contains(node) === true);
  const onPointerDown = (event: PointerEvent): void => {
    const path = event.composedPath();
    const nodes = path.length > 0 ? path : [event.target];
    if (nodes.some((node) => isDomNode(node) && contains(node))) return;
    const origin = nodes[0] ?? null;
    if (popup && isDomNode(origin) && inEditorModalDialog(origin, popup)) return;
    if (options.focusGrid && isElementNode(popup))
      releaseKeyboard(popup, contains, nodes, options.focusGrid);
    options.close(event);
  };
  doc.addEventListener('pointerdown', onPointerDown, true);
  return () => doc.removeEventListener('pointerdown', onPointerDown, true);
}
