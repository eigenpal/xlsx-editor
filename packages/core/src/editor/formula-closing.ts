// A refused comparison can need double quotes (`quotedComparison`). The other offer is for a
// formula that a commit refused only because its last `)` characters are
// missing, such as `=AVERAGEIF(C5:C12,"Kitchen",G5:G12`. It reads text only: no DOM and no
// evaluation, and it changes nothing. `formula-closing-offer.ts` shows it, and the user takes it.
//
// A call and a group each end with a `)` (ECMA-376 Part 1, 18.17.2 and 18.17.2.4), and a comma
// separates the arguments of a call. The standard does not say how an editor corrects text. So the
// rule here is strict: the end of the text must be the only place for the missing characters.
//
// - The store and the commit accept the text with them (`readFormulaInput`, `shortCall`).
// - Each call that they close is a listed function with a number of arguments that it takes
//   (18.17.7). No argument of the formula is empty.
// - No other places for them give a formula that the editor accepts. `=SUM(B2+C2` can also be
//   `=SUM(B2)+C2`, and `=SUM(B2,MAX(C2,D2` can be `=SUM(B2,MAX(C2),D2)`, so both get none. Only the
//   user knows which one is right. A group around one operand, as in `=(B2)+C2`, does nothing, so
//   `=(B2+C2` has one reading.
// - No text in quotes (18.17.2.1) after the first open `(` has a parenthesis: it can be the missing
//   one. A sheet name in apostrophes can have them, because the workbook proves that name.

import { readFormulaInput } from '../store/formula/format.ts';
import { formulaScope } from '../store/formula/references.ts';
import {
  MAX_FORMULA_DEPTH,
  MAX_FORMULA_LENGTH,
  tokenizeFormula,
  type FormulaToken,
} from '../store/formula/tokenizer.ts';
import type { CellEditing } from './cell-editing.ts';
import { shortCall, unquotedCriterionAt } from './formula-arguments.ts';
import { isWorkbookName } from './formula-names.ts';
import { takesArguments } from './formula-suggest.ts';

/** One more end than a text can need. */
const CLOSING_MARKS = ')'.repeat(MAX_FORMULA_DEPTH + 1);

/**
 * The most tokens and the most whole formulas that the search for other places reads. Past them,
 * nothing proves that the end is the only place, so there is no offer.
 */
const MAX_STEPS = 20_000;
const MAX_READS = 32;

/** The functions that can give a reference, so a `:` can follow their `)`, as in `INDEX(…):B9`. */
const GIVES_REFERENCE = new Set(['CHOOSE', 'IF', 'INDEX', 'INDIRECT', 'OFFSET']);

/** Formula text, without its `=`, that has `count` more `)` at its end than the text it came from. */
interface ClosedFormula {
  readonly text: string;
  readonly count: number;
  readonly tokens: readonly FormulaToken[];
}

/**
 * `text`, without its `=`, with each missing `)` at its end, or null when they do not make it
 * readable. The first surplus mark tells how many pairs are open. A brace cannot close here, so an
 * incomplete array-constant gives null.
 */
export function closedFormula(text: string): ClosedFormula | null {
  const trial = text + CLOSING_MARKS.slice(0, Math.max(0, MAX_FORMULA_LENGTH - text.length));
  const checked = tokenizeFormula(trial);
  const end = checked.ok ? trial.length : checked.problem === 'unbalanced' ? checked.at : 0;
  if (end <= text.length) return null;
  const closed = trial.slice(0, end);
  const read = tokenizeFormula(closed);
  return read.ok ? { text: closed, count: end - text.length, tokens: read.tokens } : null;
}

/** One open bracket, with what is directly inside it so far. It never changes: a branch shares it. */
interface Bracket {
  readonly at: number;
  /** The function of a call, or null for a group and an array-constant. */
  readonly name: string | null;
  readonly array: boolean;
  /** The arguments so far. The last one can still be empty. */
  readonly places: number;
  readonly operators: number;
  /** The argument at this point has text. */
  readonly filled: boolean;
  readonly outer: Bracket | null;
}

/** Whether the bracket can end here: no argument is empty, and the call takes this number. */
const canEnd = ({ name, places, filled }: Bracket): boolean =>
  (filled || places === 0) && (name === null || takesArguments(name, places) !== false);

/** Whether a new `)` for this bracket means something: a group around one operand does nothing. */
const useful = ({ name, places, operators }: Bracket): boolean =>
  name !== null || operators > 0 || places > 1;

/**
 * The brackets that are open at the end of `text`, from the inner one, when the end is the only
 * place for their `count` closing marks. Null when another place is possible, when the text has an
 * empty argument, or when the search is too long. `accepts` judges a whole formula.
 */
function openToEnd(
  text: string,
  tokens: readonly FormulaToken[],
  count: number,
  accepts: (text: string) => boolean
): readonly Bracket[] | null {
  let [steps, reads] = [0, 0];
  let atEnd: Bracket[] | null = null;
  /**
   * Read the tokens from the index `from`, inside `top`. `left` marks have no place yet, and
   * `marks` are the new places so far. True when another formula is possible, or the search stops.
   */
  const search = (from: number, top: Bracket | null, left: number, marks: number[]): boolean => {
    // Whether an operand ends before the token. The search continues after a new `)`, which is one.
    let operand = marks.length > 0;
    let called: string | null = null;
    for (let i = from; i < tokens.length; i += 1) {
      const token = tokens[i]!;
      const { kind, text: word, start: at } = token;
      if (kind === 'space') continue;
      if ((steps += 1) > MAX_STEPS) return true;
      const ends = kind === 'close' || kind === 'arrayClose';
      const range = kind === 'operator' && word === ':';
      // Before a `)`, a new one gives the same text as after it.
      if (operand && !ends && left > 0 && top && !top.array && useful(top) && canEnd(top))
        if (!range || GIVES_REFERENCE.has(top.name?.toUpperCase() ?? ''))
          if (search(i, top.outer, left - 1, [...marks, at])) return true;
      if (ends) {
        if (!top || !canEnd(top)) return false;
        top = top.outer;
        operand = true;
      } else if (kind === 'separator') {
        // A comma outside all brackets separates nothing, and one after another is an empty argument.
        if (!top?.filled) return false;
        top = { ...top, places: top.places + 1, filled: false };
        operand = false;
      } else {
        const sign = kind === 'operator';
        if (top) {
          const operators = top.operators + (sign && !range ? 1 : 0);
          top = { ...top, places: Math.max(top.places, 1), operators, filled: true };
        }
        const array = kind === 'arrayOpen';
        const opens = array || kind === 'open';
        const inside = { places: 0, operators: 0, filled: false };
        if (opens) top = { at, name: called, array, ...inside, outer: top };
        // A percent sign follows its operand and ends it. A sign, as in `-B2`, does not.
        operand = sign ? word === '%' : !opens && kind !== 'function';
      }
      called = kind === 'function' ? word : null;
    }
    const open: Bracket[] = [];
    for (let next = top; next; next = next.outer) open.push(next);
    if (!open.every(canEnd)) return false;
    if (marks.length === 0) {
      atEnd = open;
      return false;
    }
    if ((reads += 1) > MAX_READS) return true;
    const cuts = [0, ...marks, text.length];
    const parts = cuts.slice(1).map((cut, i) => text.slice(cuts[i], cut));
    return accepts(parts.join(')') + ')'.repeat(left));
  };
  return search(0, null, count, []) ? null : atEnd;
}

/** The offer for a refused draft. `draft` is the whole new text, with its `=`. */
export type ClosingFix =
  | { readonly draft: string; readonly count: number }
  | { readonly draft: string; readonly condition: string; readonly offset: number };

// An operator and its numeric value form one string (ECMA-376 Part 1, 18.17.2.1,
// 18.17.7.55 and 18.17.7.307). Never turn a reference, an expression or a name into text.
// A correction needs an explicit choice and only changes the draft.
function quotedComparison(edits: CellEditing, draft: string): ClosingFix | null {
  const problem = unquotedCriterionAt(draft);
  const { target, opened } = edits;
  if (!problem || !target || isWorkbookName(target, problem.name)) return null;
  const { offset } = problem;
  const part = /^(?:<>|>=|<=|=|<|>)-?[0-9]{1,12}(?:\.[0-9]{1,6})?(?=\s*[,)])/.exec(
    draft.slice(offset)
  )?.[0];
  if (!part) return null;
  const condition = `"${part}"`;
  const fixed = draft.slice(0, offset) + condition + draft.slice(offset + part.length);
  if (
    !readFormulaInput(fixed.slice(1), formulaScope(target.pkg)).ok ||
    shortCall(edits, fixed, opened)
  )
    return null;
  return { draft: fixed, condition, offset };
}

/** Suggest a quoted numeric condition or an unambiguous closing parenthesis at the end. */
export function closingFix(edits: CellEditing): ClosingFix | null {
  const { draft, refusal, target, opened } = edits;
  if (!draft?.startsWith('=') || !target || !refusal) return null;
  // A save commits first, and gives the refusal of that commit as its own.
  if (edits.refusedBy !== 'commit' && refusal.command !== 'save') return null;
  if (refusal.code === 'formula-syntax' && refusal.formulaCorrection === 'quote-criterion')
    return quotedComparison(edits, draft);
  if (refusal.code !== 'unreadable-formula') return null;
  if (refusal.missingArgument || !refusal.formulaCorrection?.startsWith('close-parenthes'))
    return null;
  const text = draft.slice(1);
  const closed = closedFormula(text);
  if (!closed) return null;
  const scope = formulaScope(target.pkg);
  const accepts = (formula: string): boolean => readFormulaInput(formula, scope).ok;
  const fixed = `=${closed.text}`;
  if (!accepts(closed.text) || shortCall(edits, fixed, opened)) return null;
  const read = closed.tokens.filter((token) => token.start < text.length);
  const open = openToEnd(text, read, closed.count, accepts);
  const first = open?.at(-1);
  if (!open || !first) return null;
  // A name of the workbook with the text of a function can take other arguments (18.17.2.5).
  const known = ({ name, places }: Bracket): boolean =>
    name === null || (takesArguments(name, places) === true && !isWorkbookName(target, name));
  const quoted = read.some((t) => t.kind === 'string' && t.start > first.at && /[()]/.test(t.text));
  return open.every(known) && !quoted ? { draft: fixed, count: closed.count } : null;
}
