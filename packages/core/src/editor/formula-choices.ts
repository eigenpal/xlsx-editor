// The rows of the list of an open formula (`formula-draft.ts`): the functions, the worksheets, and
// the defined names that complete the name at the caret, and the words of each row. The list itself
// is `formula-menu.ts`. Nothing here has a DOM.
//
// A function name and a worksheet name can be the same text. ECMA-376 Part 1 tells them apart by the
// next character: a "(" makes a call (18.17.2.4), and a "!" makes a sheet prefix (18.17.2.3). Before
// that character the standard is silent, so the order here is a rule of this editor: a complete
// defined name, then the function, then the worksheet. The test `__tests__/formula-choices.test.ts`
// holds it.

import type { EditingHost, EditTarget } from './editing-host.ts';
import type { Draft } from './formula-draft-history.ts';
import { formulaHintLabels, formulaChoiceLabel } from './formula-labels.ts';
import { FORMULA_MENU_ROWS, type FormulaMenu } from './formula-menu.ts';
import { isWholeName, type FormulaNameChoice, type FormulaNames } from './formula-names.ts';
import type { VisibleArea } from './host-frame.ts';
import { formulaHint, formulaSuggestions, type FormulaSuggestion } from './formula-suggest.ts';

/** One row: a function, or a worksheet or a defined name. */
export type FormulaChoice = FormulaSuggestion | FormulaNameChoice;

/** The rows for the name at the caret of `draft`, at most `FORMULA_MENU_ROWS`. */
export function formulaChoices(
  names: FormulaNames,
  { text, start, end }: Draft,
  target: EditTarget | null
): readonly FormulaChoice[] {
  const functions = formulaSuggestions(text, start, end);
  if (!target) return functions;
  const matches = names.suggest(text, start, end, target);
  if (matches === null) return [];
  if (matches.length === 0) return functions;
  // Keep room for each kind. Tab on a complete defined name must never choose a longer name.
  const exact = matches.filter((item) => item.exact);
  const other = matches.filter((item) => !item.exact);
  const limit = FORMULA_MENU_ROWS - exact.length - Math.min(other.length, 2);
  // `formulaSuggestions` puts the whole name first. The last letter of `=INDEX` must not move Tab
  // from the function to a worksheet `Index`.
  const whole = functions.length > 0 && isWholeName(text, start, functions[0]!.name) ? 1 : 0;
  const rows = [
    ...exact.filter((item) => item.kind === 'name'),
    ...functions.slice(0, whole),
    ...exact.filter((item) => item.kind === 'sheet'),
    ...functions.slice(whole, limit),
    ...other,
  ].slice(0, FORMULA_MENU_ROWS);
  return rows.length === 1 && rows[0]!.text === text ? [] : rows;
}

/** Whether `choice` is a complete defined name or call: it denotes a value as typed. */
export const isWhole = (choice: FormulaChoice | undefined): boolean =>
  !!choice && ('kind' in choice ? choice.kind === 'name' && choice.exact : !!choice.complete);

/** What the list calls and reads. */
interface ChoiceActions {
  accept(index: number): void;
  readonly scroller: HTMLElement | undefined;
  /** The picked cells that must stay in view, or undefined with no such pick. */
  readonly clear: (() => VisibleArea | null) | undefined;
}

/**
 * Show the rows `choices` at `field`, or with none, the hint of the argument at the caret. The
 * reason of a refused commit describes the field alone until the user types again.
 */
export function showChoices(
  menu: FormulaMenu,
  field: HTMLTextAreaElement,
  draft: Draft,
  choices: readonly FormulaChoice[],
  t: EditingHost['t'],
  { accept, scroller, clear }: ChoiceActions
): void {
  const plain = choices.length === 0 && field.getAttribute('aria-invalid') !== 'true';
  const hint = plain ? formulaHint(draft.text, draft.end) : null;
  menu.show(
    field,
    choices.map((choice) => formulaChoiceLabel(choice, t)),
    hint && formulaHintLabels(hint, t),
    t('formulaBar.suggestions'),
    accept,
    scroller,
    clear
  );
}
