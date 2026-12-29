// The marks of a stored formula while its cell is selected and no edit is open: the references get
// their colors in the formula bar (`formula-ink.ts`) and an outline of the same color on the grid
// (`formula-outlines.ts`). A pointer over a reference in the bar emphasizes its outline.
//
// The marks only show what the cell stores (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40). They
// open no edit, move no selection, take no key, and calculate nothing. So they also show in view
// mode, on a protected sheet, and in a connected workbook. An open edit and a formula bar field
// with the keyboard have their own marks (`formula-draft.ts`), and then these go.
//
// Only one selected cell shows them, with its merged range (`x:mergeCell`, 18.3.1.54). A larger
// selection is about its own cells. A cell whose protected sheet hides its content
// (`CT_CellProtection/@hidden`, 18.8.33) gives no text here (`shownContent`), so it has no marks.
//
// The class has no listener of the workbook and no timer: the formula draft calls it after each
// notice of the editor and after each paint. The text is read again only when it changes. The
// standard does not say how an editor marks a stored formula: the test
// `__tests__/formula-inspection.test.ts` holds these rules.

import type { CellEditing } from './cell-editing.ts';
import type { EditorSnapshot } from './editor-model.ts';
import { FormulaInk } from './formula-ink.ts';
import { FormulaOutlines } from './formula-outlines.ts';
import { formulaReferences } from './formula-point.ts';
import type { PaintedGrid } from './grid-resize.ts';
import { isMultiRange, sameRange, selectCell } from './selection.ts';

/** The stored formula of the one selected cell, with the name of its sheet, or null. */
function selectedFormula(
  { activeCell }: EditorSnapshot,
  edits: CellEditing
): { readonly text: string; readonly sheet: string } | null {
  const text = activeCell?.content;
  if (!text?.startsWith('=') || edits.editing || edits.composing) return null;
  const { target } = edits;
  if (!target || isMultiRange(target.selection)) return null;
  const { entry, sheet, selection } = target;
  const { active, range } = selection;
  if (!sameRange(range, selectCell(sheet, active, edits.merges).range)) return null;
  return { text, sheet: entry.name };
}

/** The marks of the selected stored formula of one editor. */
export class FormulaInspection {
  readonly #edits: CellEditing;
  readonly #outlines = new FormulaOutlines(true);
  readonly #ink = new FormulaInk((index) => {
    this.#hovered = index;
    this.#draw();
  });
  #grid: PaintedGrid | null = null;
  /** The formula bar field that shows the marks. */
  #bar: HTMLTextAreaElement | null = null;
  #formula: { readonly text: string; readonly sheet: string } | null = null;
  #references: ReturnType<typeof formulaReferences> = [];
  /** The reference whose text is under the pointer. */
  #hovered: number | null = null;
  /** The bar did not show the text of now yet: the next paint looks once more. */
  #late = false;

  constructor(edits: CellEditing) {
    this.#edits = edits;
  }

  /**
   * Follow the selection. `typed` is the formula field with the keyboard, or null. `bars` are the
   * formula bar fields, also the read-only ones, and `grid` is the last paint.
   */
  follow(
    snapshot: EditorSnapshot,
    typed: HTMLTextAreaElement | null,
    bars: Iterable<HTMLTextAreaElement>,
    grid: PaintedGrid | null
  ): void {
    const formula = typed ? null : selectedFormula(snapshot, this.#edits);
    if (!formula) return this.clear();
    const was = this.#formula;
    if (was?.text !== formula.text || was.sheet !== formula.sheet) {
      this.#formula = formula;
      this.#references = formulaReferences(formula.text, formula.sheet);
    }
    // No reference to this sheet, or a text past the formula limit.
    if (this.#references.length === 0) return this.#hide();
    this.#bar = [...bars].find((field) => field.isConnected) ?? null;
    this.#grid = grid;
    const marked = this.#mark();
    this.#draw();
    if (marked || this.#late) return;
    // A framework can render the text of a new active cell after this call.
    this.#late = true;
    this.#edits.host.schedule();
  }

  /** The grid painted: the outlines follow its geometry. */
  painted(grid: PaintedGrid | null): void {
    if (this.#references.length === 0) return;
    this.#grid = grid;
    if (this.#late) this.#mark();
    this.#late = false;
    this.#draw();
  }

  /** No stored formula shows its references. */
  clear(): void {
    if (!this.#formula) return;
    this.#formula = null;
    this.#references = [];
    this.#hide();
  }

  #hide(): void {
    [this.#late, this.#bar, this.#grid] = [false, null, null];
    this.#ink.clear();
    this.#outlines.clear();
  }

  /** Mark the text of the bar. False while the bar shows another text: it then has no mark. */
  #mark(): boolean {
    const bar = this.#bar;
    const shows = bar?.value === this.#formula?.text;
    if (bar && shows) this.#ink.show(bar, this.#references, null);
    else this.#ink.clear();
    return !bar || shows;
  }

  #draw(): void {
    if (this.#grid) this.#outlines.show(this.#grid, this.#references, null, this.#hovered);
  }
}
