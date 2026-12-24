// The guard on a function name that the user did not finish, such as `=su`. A name with no
// definition is valid formula text (ECMA-376 Part 1, 18.17.2.5), so the store takes `=su`, and the
// cell shows an error. Enter and Tab complete the name with the list of functions. Every other end
// of the edit, such as an arrow key, a press on a cell, a sheet tab, or a save, would store the
// incomplete text with no message. The commit of the open edit refuses it, and the draft stays.
//
// The guard is on typing, not on formulas. It looks only at the name where the user typed last, and
// at the name at the end of the text, for a field that reports no typing. The name must start the
// name of a listed function and have no `(` (18.17.2.4). These stay as they are:
// - a name that the workbook holds (`isWorkbookName`): the guard never says which kind it is;
// - a name that the formula had when the edit opened, and a pasted or dropped formula;
// - a name that the user typed past, such as `=Rate*2`: the user can define `Rate` later;
// - text from `enterValue`, a paste in the grid, and the store.
//
// Nothing here chooses a function or changes the draft. The test
// `__tests__/formula-unfinished.test.ts` holds these rules.

import { tokenizeFormula } from '../store/index.ts';
import type { CellEditing } from './cell-editing.ts';
import type { EditRefusal } from './cell-input.ts';
import { isWorkbookName } from './formula-names.ts';
import { unfinishedCallAt } from './formula-suggest.ts';

/** The last text that each editor's fields took, and the caret after it, or null for a paste. */
const typed = new WeakMap<CellEditing, { readonly text: string; readonly caret: number | null }>();

/**
 * Note the text and the caret of `field` after an input event of the type `kind`. Returns whether
 * the user typed the text, so its last name can be completed. A paste, a drop, and an undo give a
 * whole text: Tab and Enter commit it.
 */
export function noteTyping(edits: CellEditing, field: HTMLTextAreaElement, kind: string): boolean {
  const pasted = /^insertFrom(?!Composition)/.test(kind);
  typed.set(edits, { text: field.value, caret: pasted ? null : field.selectionEnd });
  return !pasted && !kind.startsWith('history');
}

/** Whether the formula `text` has the unqualified name `word`, in any case (18.17.2.5). */
function hasName(text: string, word: string): boolean {
  const read = text.startsWith('=') ? tokenizeFormula(text.slice(1)) : undefined;
  if (!read?.ok) return false;
  const key = word.toUpperCase();
  return read.tokens.some((t) => t.kind === 'name' && !t.sheet && t.text.toUpperCase() === key);
}

/**
 * The refusal of a commit of `text` whose last typed name is unfinished, or null. `opened` is the
 * content of the cell when the edit opened.
 */
export function unfinishedName(
  edits: CellEditing,
  text: string,
  opened: string
): EditRefusal | null {
  const { target } = edits;
  if (!target || !text.startsWith('=') || text === opened) return null;
  const last = typed.get(edits);
  const at = last?.text === text ? last.caret : text.length;
  if (at === null) return null;
  for (const caret of new Set([at, text.length])) {
    // A space after the name does not finish it.
    const word = unfinishedCallAt(text, text.slice(0, caret).trimEnd().length);
    if (word !== null && !isWorkbookName(target, word) && !hasName(opened, word))
      return { code: 'unfinished-name', subject: word };
  }
  return null;
}
