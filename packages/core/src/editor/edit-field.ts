// The field that holds the keyboard of the open cell edit. One edit shows in two fields: the cell
// editor in the grid, and the content field of the formula bar or a field of the host. Each field
// keeps its own caret and selection, and `XlsxEditorInstance.focus()` always takes the cell editor,
// whose caret is at the end of a text that the other field typed. A menu or a toolbar popup that
// closes must give the keyboard back to the field that had it, so the next key goes to the caret
// that the user set. This module keeps that field for each editor. A focus that enters the grid
// clears it (`surface-render.ts`), so a field never takes the keyboard of a later edit in the cell.
// ECMA-376 defines the formula that a commit stores (Part 1, 18.3.1.40, `x:f`, CT_CellFormula), and
// it says nothing about the focus or the caret of an editor.

import { editorHostDocument } from './host-realm.ts';
import type { XlsxEditorInstance } from './editor-instance.ts';

/** Whether `focusOpenEdit` moves the focus to a field now. */
let returning = false;

/** The field outside the grid that last held the keyboard of each editor's cell edit. */
const fields = new WeakMap<object, HTMLElement>();

/**
 * Keep `field`, a field outside the grid that edits the active cell, as the one that has the
 * keyboard. The formula bars call it when their content field takes the focus. @internal
 */
export function holdEditField(editor: object | null | undefined, field: HTMLElement): void {
  if (editor) fields.set(editor, field);
}

/** Forget the field of `editor`: the grid or its cell editor took the keyboard. */
export function releaseEditField(editor: object): void {
  fields.delete(editor);
}

/**
 * Keep the focused field that typed `text` through `setEditText`, such as a formula field of the
 * host. A call from code, with the focus on another control, keeps nothing.
 */
export function holdTypingField(editor: object, text: string): void {
  // Without a DOM there is no document to ask.
  let el = (editorHostDocument(editor) as Document | undefined)?.activeElement;
  while (el?.shadowRoot?.activeElement) el = el.shadowRoot.activeElement;
  if (el && (el as { value?: unknown }).value === text && !el.closest('.xlsx-surface'))
    fields.set(editor, el as HTMLElement);
}

/**
 * Whether the focus that moves now is the return of the keyboard to the open edit. As with a return
 * to the grid, the press that caused it decides which popups close (`listenForPopupFocusLeave`).
 */
export const editTakesFocus = (): boolean => returning;

/**
 * Give the keyboard from the chrome back to the edit, else to the grid. With an open cell edit, it
 * goes to the field that held it last, where the caret and the selection stay as they were. A
 * field that left the page, or that cannot take the focus, gives it to the cell editor.
 * @internal
 */
export function focusOpenEdit(
  editor: Pick<XlsxEditorInstance, 'snapshot' | 'focus'> | null | undefined
): void {
  if (!editor) return;
  const field = editor.snapshot().editing ? fields.get(editor) : undefined;
  if (field?.isConnected) {
    returning = true;
    try {
      field.focus({ preventScroll: true });
    } finally {
      returning = false;
    }
    if ((field.getRootNode() as Document | ShadowRoot).activeElement === field) return;
  }
  editor.focus();
}
