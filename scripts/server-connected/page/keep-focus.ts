// Keep the keyboard where the user left it while the page updates. An update can make the editor
// inert or hide a control for a moment, and the browser then moves the focus to the page body.
// The focus returns when the element works again. It never moves away from another control, it
// never enters an inert editor, and it sends no key and no edit.

const usable = (el: HTMLElement) =>
  el.isConnected && !el.closest('[inert], [hidden]') && !el.matches(':disabled');

export function keepFocus(
  editor: HTMLElement,
  panel: HTMLElement,
  focusEditor: () => void,
  document: Document = editor.ownerDocument
) {
  /** The element that lost the focus to an update of the page, never to the user. */
  let held: HTMLElement | null = null;
  const focused = () => {
    const el = document.activeElement as HTMLElement | null;
    return el === document.body ? null : el;
  };
  const forget = () => {
    held = null;
  };
  // The user chose another place. A button of the page prevents the default and takes no focus.
  const onPress = (e: Event) => {
    if (!e.defaultPrevented) forget();
  };
  // A Tab or a window switch can leave the page while the editor is inert. Restore the
  // keyboard only after the page has it again and no other control received it.
  const view = document.defaultView;
  // A closed dialog can focus the same element again.
  const onFocus = (e: Event) => {
    if (e.target !== held) forget();
  };
  const restore = () => {
    if (!held || !document.hasFocus()) return;
    const now = focused();
    // The browser can move the focus after the update. Until then the element still has it.
    if (now && now !== held) return forget();
    if (usable(held)) {
      const el = held;
      forget();
      if (!now) el.focus({ preventScroll: true });
    } else if (!editor.inert && (editor.contains(held) || panel.hidden)) {
      // The control is gone: a closed cell edit, or the last edit to review.
      forget();
      focusEditor();
    }
  };
  // A control on the page can receive focus in the same turn as the window.
  const onReturn = () => queueMicrotask(restore);
  document.addEventListener('mousedown', onPress);
  document.addEventListener('focusin', onFocus);
  view?.addEventListener('focus', onReturn);
  return {
    /** Run one update of the page, then give the focus back if an update took it. */
    during(update: () => void) {
      const before = focused();
      const ours = before && (editor.contains(before) || panel.contains(before));
      if (before && before !== held) held = ours && usable(before) ? before : null;
      update();
      restore();
    },
    dispose() {
      forget();
      document.removeEventListener('mousedown', onPress);
      document.removeEventListener('focusin', onFocus);
      view?.removeEventListener('focus', onReturn);
    },
  };
}
