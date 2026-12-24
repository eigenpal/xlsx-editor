// The advice on a formula that the store refused when a user committed it. It adds to the refusal
// what `refusalText` shows. No DOM, no write, and no change to the draft.

import { MAX_FORMULA_DEPTH, MAX_FORMULA_LENGTH, tokenizeFormula } from '../store/index.ts';
import { readFormulaInput } from '../store/formula/format.ts';
import { formulaSymbolAt } from '../store/formula/name-characters.ts';
import { PREDEFINED_FUNCTIONS } from '../store/formula/predefined-functions.generated.ts';
import { formulaScope } from '../store/formula/references.ts';
import type { FormulaToken } from '../store/formula/tokenizer.ts';
import type { EditRefusal } from './cell-input.ts';
import { missingArgumentOf } from './formula-arguments.ts';
import { isWorkbookName, type FormulaNameSource } from './formula-names.ts';

/**
 * The formula notation (ECMA-376 Part 1, 18.17.2.1 and 18.17.2.2) that a character stands for in
 * other notations or in text with typographic punctuation. An apostrophe is in `wrongCharacter`.
 */
const NOTATION: ReadonlyMap<string, string> = new Map(
  (
    [
      ['*', '\u2022\u00d7\u2217\u22c5\u00b7'],
      ['/', '\u00f7\u2044\u2215'],
      ['-', '\u2010\u2011\u2012\u2013\u2014\u2212'],
      ['"', '\u201c\u201d\u201e\u201f\uff02'],
      ['<=', '\u2264'],
      ['>=', '\u2265'],
      ['<>', '\u2260'],
      ['^2', '\u00b2'],
      ['^3', '\u00b3'],
    ] as const
  ).flatMap(([notation, characters]) => [...characters].map((c) => [c, notation] as const))
);
/** The ASCII characters of the notation that also have a full-width form, 0xFEE0 higher. */
const FULL_WIDTH = '%&()*+,-/:<=>^{}';
/** A character that does not show: a space, a control character or a format character. */
const HIDDEN = /^[\p{Z}\p{C}]$/u;

/** The first character of a refused formula that can only be in quoted text, or null. */
function wrongCharacter(
  text: string,
  target: FormulaNameSource
): NonNullable<EditRefusal['formulaCharacter']> | null {
  const at = formulaSymbolAt(text, formulaScope(target.pkg));
  if (at < 0) return null;
  const character = String.fromCodePoint(text.codePointAt(at)!);
  // The `=` of the draft comes first, and people count from 1.
  const position = [...text.slice(0, at)].length + 2;
  if (HIDDEN.test(character)) return { position };
  const ascii = String.fromCodePoint(Math.max(0, character.codePointAt(0)! - 0xfee0));
  let replacement = FULL_WIDTH.includes(ascii) ? ascii : NOTATION.get(character);
  // Apostrophes go around a sheet name (18.17.2.3), and double quotes around text.
  if (/[\u2018\u2019\u201a\u201b]/.test(character))
    replacement = /[\u2018\u2019]!/.test(text) ? "'" : '"';
  return { position, character, ...(replacement === undefined ? {} : { replacement }) };
}

const CLOSING_MARKS = ')'.repeat(MAX_FORMULA_DEPTH + 1);

// ECMA-376 Part 1, 18.3.1.40 (x:f, CT_CellFormula), 18.17.2 (syntax), 18.17.2.1
// (constants) and 18.17.2.4 (functions). The scanner can identify an open string even
// inside a function. Its closing quote can precede a comma or a closing parenthesis.
// Never change the draft or copy its text into a message. Only one visible character is named.
export function withFormulaCorrection(refusal: EditRefusal, edit: FormulaDraft): EditRefusal {
  const { draft, target } = edit;
  if (!draft?.startsWith('=') || draft.length > MAX_FORMULA_LENGTH) return refusal;
  const text = draft.slice(1);
  if (refusal.code === 'unsupported-function' && target) {
    const name = suggestedFunction(text, refusal.subject ?? '', target);
    return name === null ? refusal : { ...refusal, suggestedFunction: name };
  }
  if (refusal.code !== 'unreadable-formula') return refusal;
  // First: a missing parenthesis or quote can be the effect of such a character.
  const wrong = target && wrongCharacter(text, target);
  if (wrong) return { ...refusal, formulaCharacter: wrong };
  const result = tokenizeFormula(text);
  if (result.ok) return refusal;
  if (result.problem === 'unbalanced') {
    if (result.at === text.length) {
      // The first surplus mark tells how many pairs are open. A brace cannot close
      // here. Do not suggest parentheses when an array constant is incomplete.
      const trial = text + CLOSING_MARKS.slice(0, MAX_FORMULA_LENGTH - text.length);
      const checked = tokenizeFormula(trial);
      const end = checked.ok ? trial.length : checked.problem === 'unbalanced' ? checked.at : 0;
      const closed = end > text.length ? tokenizeFormula(trial.slice(0, end)) : null;
      if (closed?.ok) {
        // More parentheses are not all that a call such as `ROUND(F20` needs (18.17.7.278).
        const missing = target && missingArgumentOf(closed.tokens, target, edit.opened);
        return {
          ...refusal,
          formulaCorrection: end === text.length + 1 ? 'close-parenthesis' : 'close-parentheses',
          ...(missing ? { missingArgument: missing } : {}),
        };
      }
    } else if (
      text[result.at] === ')' &&
      tokenizeFormula(text.slice(0, result.at) + text.slice(result.at + 1)).ok
    ) {
      return { ...refusal, formulaCorrection: 'extra-parenthesis' };
    }
  }
  if (result.problem === 'unterminated-string')
    return { ...refusal, formulaCorrection: 'close-string' };
  if (
    result.problem === 'unexpected-character' &&
    text[result.at] === ';' &&
    target &&
    needsCommas(text, target)
  )
    return { ...refusal, formulaCorrection: 'comma-separator' };
  return refusal;
}

/** The text of the open edit, and the workbook that it is for. */
interface FormulaDraft {
  readonly draft: string | null;
  readonly target: FormulaNameSource | null;
  /** The content of the cell when the edit opened. */
  readonly opened?: string;
}

/**
 * Whether the editor accepts `text` after `fix` of each token. `fix` gets the token, its text as
 * typed, and whether a call is directly around it, and gives null to stop. `readable` is `text`, or
 * a form of the same length that the tokenizer can read. False for text with an array-constant,
 * where a semicolon separates rows (18.17.2.1), or with a reference to another workbook.
 */
function acceptedAfter(
  text: string,
  readable: string,
  target: FormulaNameSource,
  fix: (token: FormulaToken, typed: string, inCall: boolean) => string | null
): boolean {
  const read = tokenizeFormula(readable);
  if (!read.ok) return false;
  const calls: boolean[] = [];
  let out = '';
  let before: FormulaToken['kind'] | undefined;
  for (const token of read.tokens) {
    const { kind, start } = token;
    if (kind === 'arrayOpen' || ('sheet' in token && token.sheet?.book !== undefined)) return false;
    if (kind === 'open') calls.push(before === 'function');
    else if (kind === 'close') calls.pop();
    const typed = text.slice(start, start + token.text.length);
    const fixed = fix(token, typed, calls.at(-1) === true);
    if (fixed === null) return false;
    out += fixed;
    before = kind;
  }
  return readFormulaInput(out, formulaScope(target.pkg)).ok;
}

/**
 * Whether commas in place of the semicolons between arguments are all that `text` needs. A comma
 * separates arguments (argument-list, ECMA-376 Part 1, 18.17.2.4). With a comma in the text too, it
 * can be a decimal mark (`SUM(1,5;2)`), and in a group it is the union operator (18.17.2.2), so
 * neither gets advice. A semicolon in a string or a quoted name is not a separator and stays.
 */
function needsCommas(text: string, target: FormulaNameSource): boolean {
  return acceptedAfter(text, text.replaceAll(';', ','), target, ({ kind }, typed, inCall) => {
    if (kind !== 'separator') return typed;
    return typed === ';' && inCall ? ',' : null;
  });
}

/**
 * The one predefined function (ECMA-376 Part 1, 18.17.7) whose name is `called` with one letter
 * typed twice, such as `SUM` for `SUMM`, or null. No other difference counts: `IFS`, `DAYS` and
 * `SORT` are functions that the catalog does not have, not errors for `IF`, `DAY` and `SQRT`. A name
 * that the workbook holds can stand for a formula (18.17.2.5), so it gets no suggestion.
 */
function suggestedFunction(text: string, called: string, target: FormulaNameSource): string | null {
  // No name of the catalog has 32 characters. Only ASCII letters match without regard to case.
  if (!/^[A-Za-z][A-Za-z0-9.]{1,31}$/.test(called) || isWorkbookName(target, called)) return null;
  const key = called.toUpperCase();
  const names = new Set<string>();
  for (let i = 1; i < key.length; i += 1) {
    const name = key.slice(0, i) + key.slice(i + 1);
    if (/[A-Z]/.test(key[i]!) && key[i] === key[i - 1] && PREDEFINED_FUNCTIONS.has(name))
      names.add(name);
  }
  const [name] = names;
  if (name === undefined || names.size > 1) return null;
  const accepted = acceptedAfter(text, text, target, ({ kind }, typed) =>
    kind === 'function' && typed.toUpperCase() === key ? name : typed
  );
  return accepted ? name : null;
}
