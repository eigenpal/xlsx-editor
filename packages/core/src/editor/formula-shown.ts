// The references of the open formula that show on the grid and in its text (`formula-draft.ts`):
// which ones there are, which one is at the caret, and which ones have the stronger mark in the text.
// The formula reads once for each text and shown sheet (`formulaReferences`).

import type { TextSpan } from './formula-draft-history.ts';
import { formulaReferences, type FormulaReference } from './formula-point.ts';

export class ShownReferences {
  /** The references to cells of the shown sheet, in text order. */
  list: readonly FormulaReference[] = [];
  /** The index of the one that holds the caret or the selected text, or null. */
  atCaret: number | null = null;
  /** The indexes of the ones with the stronger mark: at the caret, and the repeated ones. */
  strong: readonly number[] = [];
  /** What `list` was read from: the text, the shown sheet, and the sheet of the edit. */
  #of: string | null = null;

  /** Whether a formula shows. */
  get open(): boolean {
    return this.#of !== null;
  }

  read(text: string, sheet: string, home: string | undefined): void {
    const from = JSON.stringify([text, sheet, home]);
    if (this.#of !== from) this.list = formulaReferences(text, sheet, home);
    this.#of = from;
  }

  /** `at` is the caret or the selected text. One change writes the references at `also` too. */
  mark(at: TextSpan | null, also: readonly TextSpan[] = []): void {
    const caret = at ? this.list.findIndex((r) => r.start <= at.start && at.end <= r.end) : -1;
    this.atCaret = caret < 0 ? null : caret;
    const starts = new Set(also.map((span) => span.start));
    this.strong = this.list.flatMap((r, i) => (i === caret || starts.has(r.start) ? [i] : []));
  }

  clear(): void {
    [this.list, this.atCaret, this.strong, this.#of] = [[], null, [], null];
  }
}
