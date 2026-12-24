// Both demos keep focus in the editor when the user presses empty space on the top bar.
//
// A browser moves the focus to the page body when the pressed place cannot take the focus. The
// open cell edit then still looks active, but the next key and Escape go to the body and do
// nothing. The editor's own chrome keeps the focus for its presses (`keepGridFocus` in
// packages/core/src/editor/chrome-focus.ts). The top bar is the demo's, so the demo does the same.
//
// The default action is stopped only when the grid, its open cell editor, or the formula bar has
// the focus. A press beside the workbook name still ends the edit of the name. A press on a
// control keeps its default action: a link, a button, a field, a label, or a menu.
//
// ECMA-376 describes no pointer or focus. `__tests__/demo-top-bar-press.test.tsx` holds the rule,
// and the browser check `scripts/verify-demo-submenus.ts` proves it in both demos.

/** The handler reads these fields from both native and synthetic events. */
export interface TopBarPress {
  readonly target: EventTarget | null;
  readonly currentTarget: EventTarget | null;
  readonly button: number;
  preventDefault(): void;
}

/** What acts on its own press in the top bar. */
const CONTROL =
  'a, button, input, select, textarea, label, summary, [tabindex], [contenteditable], ' +
  '[role="menubar"], [role="menu"], [role="dialog"], [data-popup]';

/** The parts of the editor that take typed text. The open cell editor is inside the grid. */
const TYPING = '.xlsx-surface, .xlsx-formula-bar';

/** Handles `mousedown` on the top bar. */
export function keepEditorFocus(e: TopBarPress): void {
  // The middle button starts the browser's own scroll or paste.
  if (e.button === 1) return;
  const bar = e.currentTarget as HTMLElement;
  const target = e.target as Element;
  // A synthetic event can bubble from a dialog outside the bar.
  if (!bar.contains(target)) return;
  // A page can make an ancestor of the bar focusable: only a control inside the bar counts.
  const control = target.closest(CONTROL);
  if (control && control !== bar && bar.contains(control)) return;
  // The root node, so the rule also holds in a shadow root of a host.
  const active = (bar.getRootNode() as Document | ShadowRoot).activeElement;
  // Another editor on the page keeps its own rules.
  if (!active?.closest(TYPING) || !bar.closest('.xlsx-editor')?.contains(active)) return;
  e.preventDefault();
}
