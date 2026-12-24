// The cell editing of each editor, for the engine's own callers, such as the toolbar and the
// adapters. Moved from `cell-editing.ts`, which re-exports it, to keep that file within its cap.

import type { CellEditing } from './cell-editing.ts';
import type { EditResult } from './cell-input.ts';
import { afterCommand } from './command-boundary.ts';

/** The cell editing of each editor, for the engine's own callers, such as the toolbar. */
const editings = new WeakMap<object, CellEditing>();

/** Keep `edits` as the cell editing of `editor`. */
export function registerEditing(editor: object, edits: CellEditing): void {
  editings.set(editor, edits);
}

/** The cell editing of `editor`, when the engine made it. */
export function editingOf(editor: object): CellEditing | undefined {
  return editings.get(editor);
}

/**
 * Translate the labels of the surface of `editor` again and paint it once, after its catalog
 * changed: the grid label, the accessible stale words, and the cell editor label. For the
 * adapters, which change the locale. Returns whether the engine made `editor`. @internal
 */
export function relabelEditor(editor: object): boolean {
  const edits = editings.get(editor);
  edits?.relabel();
  return !!edits;
}

/**
 * Give the keyboard to the grid of `edits` when the outermost command returns
 * (`afterCommand`), if no cell edit is open then: the `focusin` listeners of the host page run
 * after the command, which acted on the workbook, sheet and selection that it read, and a cell
 * edit that the command opened after the commit keeps the keyboard.
 */
export function focusGridAfter(edits: CellEditing, grid: () => HTMLElement | undefined): void {
  afterCommand(edits, () => {
    if (edits.draft === null) grid()?.focus({ preventScroll: true });
  });
}

/**
 * Commit the open edit of `edits` (`commit`), and hold the view of the command that asked for
 * it: the workbook, the shown sheet and the selection before the commit, with no cell edit open
 * after it. Code of the host page that runs in the commit (a listener of a DOM event) and moves
 * the view, or opens a new cell edit, refuses the command with `stale-revision`: the commit
 * stays, the new view and the new edit stay, and the command never acts on a view that it did
 * not read. A refused commit gives its own refusal (`CellEditing.refusal`).
 */
export function commitHeld(edits: CellEditing, commit: () => boolean): EditResult {
  const before = edits.target;
  // The selection holds its sheet (`sheetIndex`).
  const selection = JSON.stringify(before?.selection ?? null);
  if (!commit()) return { ok: false, refusal: edits.refusal! };
  const after = edits.target;
  const held =
    edits.draft === null &&
    after?.store === before?.store &&
    JSON.stringify(after?.selection ?? null) === selection;
  return held ? { ok: true } : edits.refuse({ code: 'stale-revision' });
}

/** Return the keyboard to the cell editor after a refusal. A field outside the grid keeps it. */
export function focusCellAfterRefusal(input: HTMLTextAreaElement, grid?: HTMLElement): void {
  const doc = input.ownerDocument;
  const active = doc.activeElement;
  if (!active || active === doc.body || active === input || grid?.contains(active)) {
    input.focus({ preventScroll: true });
  }
}
