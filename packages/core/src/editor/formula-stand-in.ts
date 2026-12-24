// The formula bar can show an edit that a scroll cannot bring back into the window.
// This includes a grid where a frozen pane fills the window (x:pane, CT_Pane, ECMA-376
// Part 1, 18.3.1.66). See `fieldRoom` and the frozen rows in formula-stand-in.test.ts.
//
// An edit that started in the grid keeps the keyboard in the cell editor (`cell-editor.ts`). When
// the user shows another sheet to take its cells (`formula-binding.ts`), the edited cell is not on
// that sheet, so its editor is not seen. The formula bar then shows what the user would see in the
// cell: the text, the caret or the selected text, the colors of the references
// (`formula-ink.ts`), and the function list or the argument help (`formula-menu.ts`). It takes no
// keyboard, so the caret, the undo list, and the composition of the cell editor stay as they are.
// A press in the bar moves the keyboard there, as at any other time.
//
// The cell editor names the edited cell and its sheet in its description, because the shown sheet is
// another one. The formula bar of an adapter shows the same words (`formulaSlice`).
//
// A scroll that only moves the edited cell out of the window is another case: its editor stays
// unseen until the next key brings the cell back (`cell-editor.ts`).
//
// A formula names a cell of another sheet with the sheet name before it (`work-sheet-prefix`,
// ECMA-376 Part 1, 18.17.2.3). The standard does not say where an editor shows such a formula: the
// test `__tests__/formula-stand-in.test.ts` holds these rules.

import { formatCellRef } from '../store/index.ts';
import type { CellEditing } from './cell-editing.ts';
import { describeField, showCaretLine } from './formula-field.ts';
import { FormulaInk, type StrongMarks } from './formula-ink.ts';

/** The attribute of a formula bar field that shows the caret of the cell editor (`editor.css`). */
const STANDS_IN = 'data-stands-in';

let wordsId = 0;

/** The formula bar field that shows the edit of an unseen cell editor. */
export class FormulaStandIn {
  #bar: HTMLTextAreaElement | null = null;
  #marked: HTMLTextAreaElement | null = null;
  #text = '';
  #pick = false;
  #cell: HTMLTextAreaElement | null = null;
  #words: HTMLElement | null = null;
  /** The text and the selected range that the bar scrolled to last. */
  #scrolled = '';
  #covered = false;
  #other: HTMLTextAreaElement | null = null;
  readonly #ink: FormulaInk;
  readonly #otherInk: FormulaInk;

  constructor(draw: () => void) {
    this.#ink = new FormulaInk(draw);
    this.#otherInk = new FormulaInk(draw);
  }

  /** A pointer can emphasize a reference in either copy of the formula. */
  get hovered(): number | null {
    return this.#ink.hovered ?? this.#otherInk.hovered;
  }

  /** The keyboard takes the emphasis in both copies until the pointer moves. */
  useCaret(): void {
    this.#ink.useCaret();
    this.#otherInk.useCaret();
  }

  /** The adapter can show the new text after it hears about the edit. */
  pending(text: string): boolean {
    return this.#other !== null && this.#other.value !== text;
  }

  clearMarks(): void {
    this.#marked = null;
    this.#text = '';
    this.#pick = false;
    this.#otherInk.clear();
    this.#ink.clear();
  }

  /** A resize can change the field that shows the edit without changing the draft. */
  roomChanged(edits: CellEditing): boolean {
    return this.#covered !== !!edits.field?.covered;
  }

  /** The list stands at a bar while this unseen field keeps its keyboard. */
  shows(field: HTMLTextAreaElement): boolean {
    return this.#cell === field;
  }

  /**
   * The field that shows the draft of `typed`, the field with the keyboard: a formula bar field
   * when the grid cannot show the edit, else `typed` itself.
   */
  follow(
    typed: HTMLTextAreaElement | null,
    edits: CellEditing,
    bars: Iterable<HTMLTextAreaElement>
  ): HTMLTextAreaElement | null {
    this.#covered = !!edits.field?.covered;
    const input = edits.input;
    const gridHidden = edits.visiting || this.#covered;
    const fromCell = typed && typed === input;
    const field = fromCell ? ([...bars].find((b) => b.isConnected && !b.readOnly) ?? null) : null;
    const bar = gridHidden ? field : null;
    if (bar !== this.#bar || (bar && typed !== this.#cell)) this.clear();
    this.#other = !typed || gridHidden ? null : fromCell ? field : input;
    if (!bar || !typed) return typed;
    [this.#bar, this.#cell] = [bar, typed];
    bar.toggleAttribute(STANDS_IN, true);
    this.#describe(typed, edits);
    return bar;
  }

  /**
   * Mark `references` in `marked`, the field with the keyboard, or in the bar that stands in for it
   * when it holds the same text, with the caret. Composed text (`marked` null) has the caret alone.
   * The bar scrolls to the caret once for each change of the text or the caret.
   */
  show(
    marked: HTMLTextAreaElement | null | undefined,
    references: Parameters<FormulaInk['show']>[1],
    active: StrongMarks,
    pick = false
  ): void {
    // F2 and a scroll can change the action of an arrow key without a text change.
    // Reuse the field only while it still holds the formula that has these marks.
    if (marked === undefined) {
      if (pick === this.#pick || !this.#marked || this.#marked.value !== this.#text) return;
      marked = this.#marked;
    }
    this.#marked = marked;
    this.#text = marked?.value ?? '';
    this.#pick = pick;
    const [bar, cell] = [this.#bar, this.#cell];
    // Both fields show the same A1 references in x:f (CT_CellFormula, ECMA-376
    // Part 1, 18.3.1.40 and 18.17.2.3.1). Only the field in use shows a caret.
    // Never put the references on top of older text or a composition in progress.
    const other = this.#other;
    if (marked && other && other.value === marked.value)
      this.#otherInk.show(other, references, active);
    else this.#otherInk.clear();
    if (!bar || !cell)
      return marked ? this.#ink.show(marked, references, active, marked, pick) : this.#ink.clear();
    this.#ink.show(bar, marked ? references : [], active, cell, !!marked && pick);
    if (bar.value !== cell.value) return;
    const at = `${cell.selectionStart},${cell.selectionEnd},${cell.value}`;
    if (at === this.#scrolled) return;
    this.#scrolled = at;
    showCaretLine(bar, true, cell);
  }

  /** The cell editor shows its own text again, or the edit closed. */
  clear(): void {
    this.#other = null;
    this.clearMarks();
    this.#bar?.removeAttribute(STANDS_IN);
    if (this.#cell && this.#words) describeField(this.#cell, this.#words.id, false);
    this.#words?.remove();
    [this.#bar, this.#cell, this.#words, this.#scrolled] = [null, null, null, ''];
  }

  /** Say which cell the unseen editor edits. A refusal can take its words away (`clearReason`). */
  #describe(cell: HTMLTextAreaElement, { cell: at, home, host }: CellEditing): void {
    if (!at || !home) return;
    if (!this.#words) {
      this.#words = cell.ownerDocument.createElement('span');
      this.#words.hidden = true;
      this.#words.id = `xlsx-formula-cell-${++wordsId}`;
      cell.after(this.#words);
    }
    const words = host.t('formulaBar.editedCell', { ref: formatCellRef(at), sheet: home.name });
    if (this.#words.textContent !== words) this.#words.textContent = words;
    describeField(cell, this.#words.id, true);
  }
}
