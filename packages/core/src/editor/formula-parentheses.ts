// Which parentheses of a formula draft belong together, for the marks beside the caret
// (`formula-ink.ts`). It reads text only: no DOM, no workbook, and no evaluation, and it changes
// nothing in the draft.
//
// A parenthesis groups an expression or holds the arguments of a call (ECMA-376 Part 1, 18.17.2 and
// 18.17.2.4). The formula tokenizer says which characters are such punctuators. One in a
// string-constant (18.17.2.1), in a sheet name in apostrophes (18.17.2.3), or in the brackets of a
// structured reference is text, and has no mark. The standard does not say how an editor shows a
// pair.
//
// A draft can be incomplete, and the tokenizer gives no tokens for a text with an open parenthesis
// or with one `)` too many. So the text is read in parts, and each part gets the ends that it
// misses. Text that the tokenizer cannot read ends the read: the pairs before it stay, and nothing
// is said about a parenthesis whose other one can be after it.

import {
  MAX_FORMULA_DEPTH,
  MAX_FORMULA_LENGTH,
  tokenizeFormula,
  type FormulaToken,
} from '../store/formula/tokenizer.ts';

/** One parenthesis to mark: its offset in the draft, and whether its other one is there. */
export interface FormulaParenthesis {
  readonly at: number;
  readonly paired: boolean;
}

/**
 * The parentheses that the read found, by their offset in the draft: the offset of the other one,
 * or null when the draft does not have it.
 */
export type ParenthesisPairs = ReadonlyMap<number, number | null>;

/** The most parts that one read takes. Each `)` with no `(` before it starts a new one. */
const MAX_PARTS = 8;
/** One more end than a text can need. */
const ENDS = ')'.repeat(MAX_FORMULA_DEPTH + 1);

const isParenthesis = (c: string | undefined): boolean => c === '(' || c === ')';

/**
 * The tokens of `part`, which can end with open parentheses, or null when it cannot be read. With
 * too many ends the tokenizer stops at the first one too many, which tells how many are missing.
 * Only the innermost open bracket can be the brace of an array-constant, which holds no
 * parentheses (18.17.2.1).
 */
function tokensOf(part: string): readonly FormulaToken[] | null {
  const read = tokenizeFormula(part);
  if (read.ok) return read.tokens;
  if (read.problem === 'empty') return [];
  if (read.problem !== 'unbalanced' || read.at !== part.length) return null;
  for (const text of [part, `${part}}`]) {
    const past = tokenizeFormula(text + ENDS);
    if (past.ok || past.problem !== 'unbalanced') continue;
    const all = tokenizeFormula(text + ')'.repeat(Math.max(0, past.at - text.length)));
    if (all.ok) return all.tokens.filter((token) => token.start < part.length);
  }
  return null;
}

/** The parentheses of the draft `text`, with its `=`. None when it is not a formula. @internal */
export function parenthesisPairs(text: string): ParenthesisPairs {
  const pairs = new Map<number, number | null>();
  if (!text.startsWith('=') || text.length - 1 > MAX_FORMULA_LENGTH) return pairs;
  let from = 1;
  for (let n = 0; n < MAX_PARTS; n += 1) {
    const part = text.slice(from);
    const read = tokenizeFormula(part);
    const problem = read.ok ? null : read.problem;
    if (problem === 'invalid-character') return pairs;
    const stop = read.ok || read.problem === 'empty' ? part.length : read.at;
    const tokens = read.ok ? read.tokens : tokensOf(part.slice(0, stop));
    if (!tokens) return pairs;
    const open: number[] = [];
    for (const { kind, start } of tokens) {
      if (kind === 'open') open.push(from + start);
      const first = kind === 'close' ? open.pop() : undefined;
      if (first === undefined) continue;
      pairs.set(first, from + start);
      pairs.set(from + start, first);
    }
    // A string with no end holds all the text after it, so no `)` follows.
    if (stop === part.length || problem === 'unterminated-string') {
      for (const at of open) pairs.set(at, null);
      return pairs;
    }
    if (problem !== 'unbalanced' || part[stop] !== ')' || open.length > 0) return pairs;
    pairs.set(from + stop, null);
    from += stop + 1;
  }
  return pairs;
}

/** Whether a parenthesis can be beside the caret, so that a read of the text is of use. @internal */
export const besideParenthesis = (text: string, caret: number): boolean =>
  isParenthesis(text[caret - 1]) || isParenthesis(text[caret]);

/**
 * The parentheses to mark for a caret at `caret`, in text order: the one before the caret, or else
 * the one after it, and its other one. One with no other is alone. The last `(` of a draft that
 * goes no further has no mark: the user writes its arguments next. @internal
 */
export function parenthesesAt(
  text: string,
  caret: number,
  pairs: ParenthesisPairs
): readonly FormulaParenthesis[] {
  const at = pairs.has(caret - 1) ? caret - 1 : caret;
  const other = pairs.get(at);
  if (other === undefined) return [];
  if (other !== null)
    return [Math.min(at, other), Math.max(at, other)].map((offset) => ({
      at: offset,
      paired: true,
    }));
  const unfinished = text[at] === '(' && text.slice(at + 1).trim() === '';
  return unfinished ? [] : [{ at, paired: false }];
}
