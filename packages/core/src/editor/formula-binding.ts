// Bind the two formula fields to the current cell edit. A toolbar reads the same
// draft steps as the fields. It must never apply a step from a previous edit.
import type { CellEditing } from './cell-editing.ts';
import { editingOf } from './editing-registry.ts';
import { FormulaDraft } from './formula-draft.ts';
import type { HistoryKind } from './formula-draft-history.ts';
import type { EditResult } from './cell-input.ts';
import type { EditorSnapshot } from './editor-model.ts';

/** The formula draft of each cell editing that the engine made. */
const drafts = new WeakMap<CellEditing, FormulaDraft>();

/** Snapshot the available draft steps separately from the saved workbook history. */
export function formulaHistory(edits: CellEditing): EditorSnapshot['formulaHistory'] {
  const draft = edits.editing && drafts.get(edits);
  if (!draft) return undefined;
  const canUndo = !!draft.stepField('undo');
  const canRedo = !!draft.stepField('redo');
  return canUndo || canRedo ? { canUndo, canRedo } : undefined;
}

/** A draft with a redo step keeps its edit open even at the first step. */
export function runFormulaStep(editor: object, kind: HistoryKind): EditResult | undefined {
  const edits = editingOf(editor);
  const draft = edits?.editing && drafts.get(edits);
  if (!draft || edits?.composing) return;
  if (!draft.stepField(kind)) {
    if (!draft.stepField(kind === 'undo' ? 'redo' : 'undo')) return;
    return { ok: false, refusal: { code: 'edit-pending' } };
  }
  return draft.toolbarStep(kind) ? { ok: true } : { ok: false, refusal: { code: 'edit-pending' } };
}

/**
 * Commit the open edit before a sheet tab or the add button acts. A formula that still waits for a
 * reference stays open with `edit-pending`, so they never store a formula that the user did not
 * finish.
 */
export function commitForSheet(edits: CellEditing): EditResult {
  if (drafts.get(edits)?.waiting) return edits.refuse({ code: 'edit-pending' });
  return edits.commit('sheet');
}

/** As `commitForSheet`, before the rename of a sheet starts. For the adapters. @internal */
export function commitForRename(editor: object): EditResult {
  const edits = editingOf(editor);
  return edits ? commitForSheet(edits) : { ok: true };
}

/** The formula bar field that has the keyboard in the open edit of `edits`, or null. */
export function openBarOf(edits: CellEditing): HTMLTextAreaElement | null {
  return drafts.get(edits)?.openBar ?? null;
}

/** The formula draft of `editor`, or undefined when the engine did not make `editor`. */
export function formulaDraftOf(editor: object): FormulaDraft | undefined {
  const edits = editingOf(editor);
  if (!edits) return undefined;
  const draft = drafts.get(edits) ?? new FormulaDraft(edits);
  drafts.set(edits, draft);
  return draft;
}

/**
 * Register `next` as a formula bar field of `editor`, in place of `last`, so that a press on the
 * grid, F4, and the function list act on it while it has the keyboard. For the adapters: give the
 * field at each mount, and null at its unmount. @internal
 */
export function bindFormulaField(
  editor: object | null | undefined,
  last: HTMLTextAreaElement | null,
  next: HTMLTextAreaElement | null
): void {
  const draft = editor ? formulaDraftOf(editor) : undefined;
  if (last) draft?.bar(last, false);
  if (next) draft?.bar(next, true);
}
