// Bind the two formula fields to the current cell edit. A toolbar reads the same
// draft steps as the fields. It must never apply a step from a previous edit.
import type { CellEditing } from './cell-editing.ts';
import { afterCommand } from './command-boundary.ts';
import { editingOf, focusCellAfterRefusal } from './editing-registry.ts';
import { FormulaDraft } from './formula-draft.ts';
import type { HistoryKind } from './formula-draft-history.ts';
import type { EditorTranslate, EditResult } from './cell-input.ts';
import type { EditorSnapshot } from './editor-model.ts';
import type { GridKeyHost } from './grid-keys.ts';
import {
  blankArgumentAt,
  completeFormula,
  coversReference,
  selectedOperand,
} from './formula-point.ts';
import { pressBase } from './formula-press.ts';
import { formatCellRef, type WorkbookIndex } from '../store/index.ts';
import { sheetNameProblem } from '../store/structure/sheet-refs.ts';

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

/** The first cell of a sheet, to ask whether a draft takes a reference. */
const FIRST = { row: 0, col: 0 };

/**
 * Whether the reference to a cell of the sheet at `index` can name that sheet alone
 * (`work-sheet-prefix`, ECMA-376 Part 1, 18.17.2.3): the name is one that a sheet can have, and no
 * other sheet has it (`CT_Sheet/@name`, 18.2.19) or its part.
 */
function namesOneSheet(index: WorkbookIndex, position: number): boolean {
  const entry = index.sheets[position];
  if (!entry?.partName || entry.kind !== 'worksheet') return false;
  const twin = index.sheets.some((s) => s !== entry && s.partName === entry.partName);
  return !twin && !sheetNameProblem(entry.name, index, position);
}

/**
 * Whether the open edit stays open while the sheet at `index` shows. An open formula goes to another
 * sheet when its next reference can be to a cell there: the last pick is live, the caret is in an
 * empty argument, the caret touches a reference or the selection is one (`coversReference`), the
 * selection is one name or number (`selectedOperand`), or the formula is not complete and takes a
 * reference at the caret. After a refused commit, no press replaces a reference that the user kept
 * (`formula-press.ts`), so the sheet stays there. A formula bar must show the draft, because the
 * edited cell is out of view. From there, the sheet of the edit always shows again.
 *
 * Such a selection in a stored formula in the formula bar is a draft too, as for a press on a cell.
 * With `opens`, its edit opens here, before the other sheet shows.
 *
 * The standard does not say what a sheet tab does in an open formula: the tests
 * `__tests__/formula-other-sheet.test.ts` and `__tests__/formula-sheet-replace.test.ts` hold these
 * rules.
 */
export function keepsForSheet(edits: CellEditing, index: number, opens: boolean): boolean {
  const { target, editing } = edits;
  const home = editing || !opens ? edits.home : target?.entry;
  if (!target || !home || edits.composing) return false;
  const draft = drafts.get(edits);
  if (index === home.index) {
    draft?.keep();
    return true;
  }
  const open = draft?.open;
  if (!open || !draft.hasBar || !namesOneSheet(target.index, index)) return false;
  const { draft: now, live } = open;
  if (!coversReference(now) && !selectedOperand(now.text, now.start, now.end)?.base) {
    if (!edits.changed) return false;
    if (!live && !blankArgumentAt(now) && completeFormula(now.text)) return false;
  }
  const { name } = target.index.sheets[index]!;
  // The edit is open when the press comes, so a press that writes nothing there is refused.
  const there = { ...open, sheet: name, edits: { target, home, editing: true, opens: true } };
  const base = pressBase(there, FIRST, 'point');
  if (base === null || typeof base === 'string') return false;
  // A live pick goes only when the press there replaces that pick, and no more of the text.
  if (live && base !== live.base) return false;
  return editing || (edits.opens && edits.begin(undefined, 'edit', false).ok);
}

/**
 * Commit the open edit before the sheet of a tab shows, where `keepsForSheet` does not keep it. A
 * complete formula stays open with `edit-pending` when the user points at one of its references, or
 * selects text of another operand, and the other sheet cannot take its place: the next key would
 * else go to a cell of that sheet. A press on a cell keeps the same drafts (`formula-press.ts`).
 */
export function commitForTab(edits: CellEditing): EditResult {
  const open = edits.editing ? drafts.get(edits)?.open : null;
  if (open && !open.held && completeFormula(open.draft.text)) {
    const { text, start, end } = open.draft;
    if (coversReference(open.draft) || selectedOperand(text, start, end))
      return edits.refuse({ code: 'edit-pending' });
  }
  return commitForSheet(edits);
}

/**
 * Commit the open edit before another sheet shows. A formula that still waits for a reference
 * stays open with `edit-pending`, so a sheet tab never stores a formula that the user did not
 * finish.
 */
export function commitForSheet(edits: CellEditing): EditResult {
  const open = edits.changed ? drafts.get(edits)?.open : null;
  // After a refused commit, keep the reason. A live reference can still move with the keys.
  if (open && ((!open.held && open.live) || blankArgumentAt(open.draft)))
    return edits.refuse({ code: 'edit-pending' });
  return edits.commit('sheet');
}

/**
 * As `commitForSheet`, before the sheets change: an add or a rename. While the formula takes
 * references from another sheet, a complete one stays open too, as for every other command.
 */
export function commitForSheetEdit(edits: CellEditing): EditResult {
  return edits.visiting ? edits.commitOpenEdit() : commitForSheet(edits);
}

/** As `commitForSheetEdit`, before the rename of a sheet starts. For the adapters. @internal */
export function commitForRename(editor: object): EditResult {
  const edits = editingOf(editor);
  return edits ? commitForSheetEdit(edits) : { ok: true };
}

/**
 * Alt with Page Down or Page Up follows the tabs. Check the next visible worksheet first:
 * the key must never commit a draft where a reference (ECMA-376 Part 1, 18.17.2.3) cannot go.
 * Neither x:selection/@activeCell (CT_Selection, 18.3.1.78) moves. See the other sheet tests.
 */
export function pickNextSheet(
  editor: Pick<GridKeyHost, 'cycleSheet'> & { snapshot(): EditorSnapshot },
  direction: 1 | -1
): boolean {
  const edits = editingOf(editor);
  if (!edits?.editing) return false;
  const { activeSheet, sheets, status } = editor.snapshot();
  if (status !== 'ready') return false;
  for (let i = 1; i < sheets.length; i += 1) {
    const next = sheets[(activeSheet + direction * i + sheets.length) % sheets.length]!;
    if (!next.visible || !next.worksheet) continue;
    if (!keepsForSheet(edits, next.index, false)) return false;
    editor.cycleSheet(direction);
    return true;
  }
  return false;
}

/** What the live region says when another sheet shows for the references of an open formula. */
export function pickingWords(t: EditorTranslate, { target, home, cell }: CellEditing): string {
  const [sheet, ref] = [target?.entry.name ?? '', cell ? formatCellRef(cell) : ''];
  return t('grid.formulaSheet', { sheet, ref, home: home?.name ?? '' });
}

/**
 * Refuse a command while the formula of `edits` shows another sheet. The message names Enter and
 * Escape, so the field of the draft takes the keyboard back when the grid or nothing has it. A
 * field or a button of the page keeps it: the page can run the command.
 */
export function refuseVisiting(edits: CellEditing): EditResult {
  const refused = edits.refuse({ code: edits.composing ? 'composing' : 'edit-pending' });
  focusDraft(edits, (field) => focusCellAfterRefusal(field, edits.host.surface()?.grid));
  return refused;
}

/**
 * Commit the open edit for a press on the grid; false when it is refused. The user left any field of
 * the page with that press. So when the formula shows another sheet, its field takes the keyboard,
 * and the keys of the message and the next press reach the draft.
 *
 * The standard does not say where the keyboard goes: `__tests__/formula-other-sheet-focus.test.ts`
 * holds these rules.
 */
export function commitForPress(edits: CellEditing): boolean {
  const { ok } = edits.commitOpenEdit();
  if (!ok) focusDraft(edits, (field) => field.focus({ preventScroll: true }));
  return ok;
}

/**
 * Give the field that had the keyboard last to `focus`, while the formula still shows another sheet
 * when the command returns: the focus listeners of the page run after the command.
 */
function focusDraft(edits: CellEditing, focus: (field: HTMLTextAreaElement) => void): void {
  afterCommand(edits, () => {
    const field = edits.visiting ? (openBarOf(edits) ?? edits.input) : null;
    if (field) focus(field);
  });
}

/** The formula bar field of the open edit of `edits` (`FormulaDraft.openBar`), or null. */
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
