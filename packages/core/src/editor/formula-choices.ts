// The rows of the list of an open formula (`formula-draft.ts`): the functions, the worksheets, and
// the defined names that complete the name at the caret, and the words of each row. The list itself
// is `formula-menu.ts`. Nothing here has a DOM.
//
// A function name and a worksheet name can be the same text. ECMA-376 Part 1 tells them apart by the
// next character: a "(" makes a call (18.17.2.4), and a "!" makes a sheet prefix (18.17.2.3). Before
// that character the standard is silent, so the order here is a rule of this editor: a complete
// defined name, then the function, then the worksheet. The test `__tests__/formula-choices.test.ts`
// holds it.

import type { CellEditing } from './cell-editing.ts';
import type { EditingHost } from './editing-host.ts';
import type { Draft } from './formula-draft-history.ts';
import { choiceHelp, hintHelp } from './formula-help.ts';
import { formulaHintLabels, formulaChoiceLabel } from './formula-labels.ts';
import type { NearbyRange } from './formula-nearby.ts';
import { FORMULA_MENU_ROWS, type FormulaMenu } from './formula-menu.ts';
import {
  FormulaNames,
  isWholeName,
  isWorkbookName,
  wordAround,
  type FormulaNameChoice,
} from './formula-names.ts';
import type { VisibleArea } from './host-frame.ts';
import {
  formulaCorrections,
  formulaHint,
  formulaSuggestions,
  type FormulaSuggestion,
} from './formula-suggest.ts';

/** One row: a function, or a worksheet or a defined name. */
export type FormulaChoice = FormulaSuggestion | FormulaNameChoice;

/**
 * The rows of the list for the caret of a draft: functions, and the names of `names` that the
 * workbook of the edit has, or only functions with no workbook. The names in scope are those of the
 * sheet `home` of the edited cell, also while another one shows. None for a complete name that the
 * list does not offer, so Enter and Tab keep it as typed.
 *
 * With no function that completes the name, the functions that the name can stand for come last. A
 * name that the workbook holds in any scope, or that is a whole sheet name, gets none. @internal
 */
export function formulaChoices(
  names: FormulaNames,
  { text, start, end }: Draft,
  { target, home }: Pick<CellEditing, 'target' | 'home'>
): readonly FormulaChoice[] {
  const source = target && { ...target, sheet: home?.index ?? target.sheet };
  const functions = formulaSuggestions(text, start, end);
  const matches = source ? names.suggest(text, start, end, source) : [];
  if (matches === null) return [];
  if (functions.length === 0 && !matches.some((item) => item.exact)) {
    const corrections = formulaCorrections(text, start, end);
    const word = corrections.length > 0 ? wordAround(text, start) : '';
    if (word === '' || (target && isWorkbookName(target, word))) return matches;
    return [...matches.slice(0, FORMULA_MENU_ROWS - corrections.length), ...corrections];
  }
  if (matches.length === 0) return functions;
  // Keep room for each kind. Tab on a complete defined name must never choose a longer name.
  const exact = matches.filter((item) => item.exact);
  const other = matches.filter((item) => !item.exact);
  // Keep the first eight positions stable, including places for workbook names. Scrolling
  // reveals the remaining functions and names, without reading any more workbook entries.
  const first = 8 - exact.length;
  const limit = first - Math.min(other.length, 2);
  // `formulaSuggestions` puts the whole name first. The last letter of `=INDEX` must not move Tab
  // from the function to a worksheet `Index`.
  const whole = functions.length > 0 && isWholeName(text, start, functions[0]!.name) ? 1 : 0;
  const split = first - Math.min(functions.length, limit);
  const rows = [
    ...exact.filter((item) => item.kind === 'name'),
    ...functions.slice(0, whole),
    ...exact.filter((item) => item.kind === 'sheet'),
    ...functions.slice(whole, limit),
    ...other.slice(0, split),
    ...functions.slice(limit),
    ...other.slice(split),
  ].slice(0, FORMULA_MENU_ROWS);
  return rows.length === 1 && rows[0]!.text === text ? [] : rows;
}

/** Whether `choice` is a complete defined name or call: it denotes a value as typed. */
export const isWhole = (choice: FormulaChoice | undefined): boolean =>
  !!choice && ('kind' in choice ? choice.kind === 'name' && choice.exact : !!choice.complete);

/**
 * Which rows the list offers while the user types. The user must have typed the text: a pick, a paste
 * and an undo offer none. A drag or a dismissed list also gives no suggestions.
 */
export class OfferedChoices {
  readonly #names = new FormulaNames();
  /** The caret after text that the user typed, whose last name can be completed. -1: it moved. */
  #typed: number | null = null;
  /** The text for which the user closed the list or hint. */
  #dismissed: string | null = null;
  #rows: readonly FormulaChoice[] = [];

  /** The rows for the caret, also when the list does not show them (`follow`). */
  get rows(): readonly FormulaChoice[] {
    return this.#rows;
  }

  /** A field took text. `caret`: the caret after it when the user typed it, else null. */
  typed(caret: number | null): void {
    this.#typed = caret;
  }

  /** The user closed the list or hint for the current text. */
  get dismissed(): boolean {
    return this.#dismissed !== null;
  }

  /** The user closed the list or hint for `text`. */
  dismiss(text: string): void {
    this.#dismissed = text;
  }

  /**
   * Follow the draft of the field with the keyboard. Returns the rows to show: none for a caret that
   * only moved to a name of a complete call, whose argument help then shows.
   */
  follow(
    draft: Draft | null,
    dragging: boolean,
    edits: Pick<CellEditing, 'target' | 'home'>
  ): readonly FormulaChoice[] {
    if (this.#dismissed !== draft?.text) this.#dismissed = null;
    if (draft && this.#typed !== null && draft.start !== this.#typed) this.#typed = -1;
    const idle = this.#typed !== null && !dragging && this.#dismissed === null;
    this.#rows =
      draft && idle && draft.start === draft.end ? formulaChoices(this.#names, draft, edits) : [];
    return this.#typed === -1 && this.#rows.some((row) => 'complete' in row) ? [] : this.#rows;
  }

  /** No formula is open. `editing`: the edit of a value stays, and it can become a formula. */
  clear(editing: boolean): void {
    this.#names.clear();
    this.#rows = [];
    this.#dismissed = null;
    if (!editing) this.#typed = null;
  }
}

/** What the list calls and reads. */
interface ChoiceActions {
  /** The field that shows the draft while the editor visits another sheet. */
  readonly at: HTMLTextAreaElement;
  accept(index: number): void;
  readonly nearby?: { readonly range: NearbyRange; take(): void } | undefined;
  readonly scroller: HTMLElement | undefined;
  /** The picked cells that must stay in view, or undefined when the last key or press picked none. */
  readonly clear: (() => VisibleArea | null) | undefined;
}

/**
 * Show the rows `choices` at `field`, or with none, the hint of the argument at the caret, with the
 * help of the active one. The reason of a refused commit describes the field alone until the user types again.
 */
export function showChoices(
  menu: FormulaMenu,
  field: HTMLTextAreaElement,
  draft: Draft,
  choices: readonly FormulaChoice[],
  t: EditingHost['t'],
  { accept, scroller, clear, at, nearby }: ChoiceActions
): void {
  const plain = choices.length === 0 && field.getAttribute('aria-invalid') !== 'true';
  const hint = plain ? formulaHint(draft.text, draft.end) : null;
  menu.show(
    at,
    choices.map((choice) => formulaChoiceLabel(choice, t)),
    hint && formulaHintLabels(hint, t),
    t('formulaBar.suggestions'),
    accept,
    scroller,
    clear,
    field,
    {
      of: (index) => {
        const choice = choices[index];
        if (choice) return choiceHelp(choice, t);
        const help = hintHelp(hint!, t);
        if (!nearby || !hint) return help;
        return {
          ...help,
          example: ['=' + hint.name + '(', nearby.range.ref, ')'] as const,
          use: t('formulaBar.help.numbersAbove', { count: nearby.range.count }),
        };
      },
      whole: (index) => isWhole(choices[index]),
      picking: clear !== undefined,
      nearby: nearby && {
        label: t('formulaBar.help.insertRange', { range: nearby.range.ref }),
        range: nearby.range,
        take: nearby.take,
      },
      words: {
        example: t('formulaBar.help.exampleLabel'),
        choose: t('formulaBar.help.choose'),
        insert: t('formulaBar.help.insert'),
        close: t('formulaBar.help.close'),
        hide: t('formulaBar.help.hide'),
        show: t('formulaBar.help.show'),
        hidden: t('formulaBar.help.hidden'),
        shown: t('formulaBar.help.shown'),
      },
    }
  );
}
