// The words of the help of an open formula: what a function does, an example of a call, and what to
// write in the argument at the caret. The words are in `formulaBar.help` of the catalog, one entry
// for each function that has a description. `formula-menu-help.ts` shows them. Nothing here has a
// DOM.
//
// Each entry follows the "Description" and the "Arguments" table of its function in ECMA-376
// Part 1, 18.17.7. The subclause of each function is beside its row in `formula-suggest.ts`. An
// entry tells what the standard defines. It never tells that this editor calculated a value, and an
// example is a fixed text: nothing reads the workbook, and nothing evaluates the example.
//
// Each function of `formula-suggest.ts` has an entry in the English catalog. When the translator of
// the host gives none, the help says that there is no description. The notes of its arguments still
// apply, because a note belongs to the phrase of the argument (`formula-labels.ts`).
//
// Work: a few lookups for each row or argument, and one pass over an example of the catalog.

import type { EditorTranslate } from './cell-input.ts';
import type { FormulaChoice } from './formula-choices.ts';
import { argumentLabel } from './formula-labels.ts';
import type { FormulaHint } from './formula-suggest.ts';

/** The help of one row of the list, or of the call around the caret. */
export interface FormulaHelp {
  /** What it does, or that there is no description. */
  readonly about: string;
  /** The example around its active argument, which is the middle part. Empty with no example. */
  readonly example: readonly [before: string, active: string, after: string] | null;
  /** What the example gives. */
  readonly use: string;
  /** What to write in the argument at the caret. */
  readonly note: string;
}

/** The text of a key that the catalog can leave out. The translator gives a missing key back. */
const optional = (t: EditorTranslate, key: string): string => {
  const text = t(key);
  return text === key ? '' : text;
};

/**
 * The example `text` in three parts: the text before the argument `active` of its first call to
 * `name`, that argument, and the rest. The first part is the whole text when the call does not have
 * that argument. A comma in quotation marks or in an inner call separates no arguments
 * (the argument-list of ECMA-376 Part 1, 18.17.2.4). @internal
 */
export function exampleParts(
  text: string,
  name: string,
  active: number
): readonly [string, string, string] {
  const whole = [text, '', ''] as const;
  let from = text.indexOf(`${name}(`);
  while (from > 0 && /[A-Z0-9.]/.test(text[from - 1]!)) from = text.indexOf(`${name}(`, from + 1);
  if (from < 0 || active < 0) return whole;
  let start = from + name.length + 1;
  let depth = 0;
  let at = 0;
  let quoted = false;
  for (let i = start; i < text.length; i += 1) {
    const mark = text[i]!;
    if (mark === '"') quoted = !quoted;
    if (quoted) continue;
    if (mark === '(') depth += 1;
    else if (depth === 0 && (mark === ',' || mark === ')')) {
      if (at === active) return [text.slice(0, start), text.slice(start, i), text.slice(i)];
      if (mark === ')') return whole;
      at += 1;
      start = i + 1;
    } else if (mark === ')') depth -= 1;
  }
  return whole;
}

function functionHelp(name: string, active: number, note: string, t: EditorTranslate): FormulaHelp {
  const about = optional(t, `formulaBar.help.functions.${name}.about`);
  if (!about) return { about: t('formulaBar.help.noDescription'), example: null, use: '', note };
  const example = optional(t, `formulaBar.help.functions.${name}.example`);
  return {
    about,
    example: example ? exampleParts(example, name, active) : null,
    use: optional(t, `formulaBar.help.functions.${name}.use`),
    note,
  };
}

/** The help of a row of the list. @internal */
export function choiceHelp(choice: FormulaChoice, t: EditorTranslate): FormulaHelp {
  if (!('kind' in choice)) return functionHelp(choice.name, -1, '', t);
  const about = t(choice.kind === 'sheet' ? 'formulaBar.help.sheet' : 'formulaBar.help.name');
  return { about, example: null, use: '', note: '' };
}

/** The help of the call around the caret. `hint` has the names of the standard. @internal */
export function hintHelp({ name, args, active }: FormulaHint, t: EditorTranslate): FormulaHelp {
  const label = argumentLabel(name, args, active);
  const note = label
    ? optional(t, `formulaBar.help.functions.${name}.argument.${label}`) ||
      optional(t, `formulaBar.help.argument.${label}`)
    : '';
  return functionHelp(name, active, note, t);
}
